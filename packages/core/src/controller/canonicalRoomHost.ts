import { Result, TaggedError, type TaggedErrorClass } from "better-result";

import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  DOCUMENT_OP_TYPES,
  type DocumentBatch,
  ID_LEASE_REFUSAL_REASONS,
  type IdLeaseKind,
  IdLeaseRefusal,
  type IdLeaseState,
  readerCapturesIn,
  validateDocumentBatch,
} from "@stll/docx-core/ops";
import { readXml, type XmlElement } from "@stll/docx-core/xml";

import { serializedTrackedChangeAuthor } from "../docx/serializer/trackedChangeAttributes";
import type { Document } from "../types/document";
import { decodeText } from "../utils/textEncoding";
import {
  type CanonicalRoomRecord,
  restoreCanonicalRoomAuthority,
} from "./canonicalRoomAuthority";
import {
  type CanonicalRoomFrame,
  decodeRoomFrame,
  encodeLeaseGrant,
  encodeLeaseRenewal,
  encodeRoomFrame,
  encodeRoomSubmission,
} from "./canonicalRoomWire";
import { reportRoomError } from "./reportRoomError";

/*
 * A room's authority, served by whoever holds the room's store: a server
 * for the clients of its sockets (`serveCanonicalRoom`), or the leading tab
 * of an origin for every tab of it (canonicalTabRoom.ts, on
 * `leadCanonicalRoom`).
 *
 * Taking a room over stores a term above every earlier one and then reads
 * every stored record, from which the authority is rebuilt. From then on the
 * host handles one request at a time, in arrival order, and appends the
 * records each request adds, under its term, before it answers or
 * broadcasts anything that depends on them. When the store refuses an
 * append (a later term took the room over, or the records it holds are not
 * the ones the host counted) or fails, the host stops without answering:
 * its clients count their unanswered calls as lost and submit them again to
 * the next host, which rebuilds from the store. Clients speak the frames of
 * canonicalRoomWire.ts; `createCanonicalSocketTransport` is one.
 *
 * A host may vouch for its peers: `admit` sees every submission, lease
 * request and presence state before it is sequenced, granted or relayed,
 * and may refuse it, for example to bind a batch's actor to the peer's
 * identity or to keep a read-only peer from editing. `listBatchAuthors`
 * lists the author names a batch writes, or says it cannot list them all.
 */

/** Why a store refused an append; see `CanonicalRoomStore.append`. */
export type CanonicalRoomAppendConflict = {
  reason: "staleTerm" | "seqConflict";
};

/** What a host appends: `records` at positions `fromSeq` on, under `term`. */
export type CanonicalRoomAppend = {
  term: number;
  /** How many records the store holds before these, as the host counts them. */
  fromSeq: number;
  records: readonly CanonicalRoomRecord[];
};

/**
 * Where a room's hosts keep its records, in order, fenced by term. A store
 * that cannot be reached rejects.
 */
export type CanonicalRoomStore = {
  /**
   * Store a term above every earlier one, then read every record stored.
   * Once it resolves, appends under any lower term are refused.
   */
  takeOver(): Promise<{ term: number; records: readonly unknown[] }>;
  /**
   * Store `records` after the stored ones, durably, or refuse: `staleTerm`
   * when a later term took the room over, `seqConflict` when the store does
   * not hold exactly `fromSeq` records.
   */
  append(
    append: CanonicalRoomAppend,
  ): Promise<Result<void, CanonicalRoomAppendConflict>>;
};

const CanonicalRoomHostErrorBase: TaggedErrorClass<"CanonicalRoomHostError"> =
  TaggedError("CanonicalRoomHostError");

/**
 * What went wrong in a room's host. The host stops on `storeUnavailable`
 * (the store rejected), `staleTerm` and `seqConflict` (it refused an
 * append), and cannot start on `restoreFailed` (the stored records do not
 * rebuild the room's sequencer). `invalidRequest`: a peer's frame or batch
 * is malformed and was dropped unanswered. `taskFailed`: request handling
 * failed unexpectedly. `socketUnavailable`: a peer socket failed.
 * On `submissionFailed` the request was refused and the host can keep serving.
 */
export class CanonicalRoomHostError extends CanonicalRoomHostErrorBase<{
  message: string;
  reason:
    | "storeUnavailable"
    | "restoreFailed"
    | "staleTerm"
    | "seqConflict"
    | "invalidRequest"
    | "submissionFailed"
    | "taskFailed"
    | "socketUnavailable";
  cause?: unknown;
}> {}

const hostError = (
  reason: CanonicalRoomHostError["reason"],
  message: string,
  cause?: unknown,
) =>
  new CanonicalRoomHostError({
    reason,
    message,
    ...(cause === undefined ? {} : { cause }),
  });

/** A request a host may admit or refuse; a lease without `kind` is a grant. */
export type CanonicalRoomRequest =
  | { type: "submit"; batch: DocumentBatch }
  | { type: "lease"; actor: string; kind?: IdLeaseKind }
  | { type: "presence"; state: unknown };

/**
 * A host's decision on a request. A refused submission is answered as a
 * `notAdmitted` rejection and a refused lease call as a `notAdmitted`
 * refusal, both with `message`; a refused presence state is not relayed.
 */
export type CanonicalRoomAdmission =
  { type: "admit" } | { type: "refuse"; message: string };

const AUTHOR = "author";

/** The local part of an XML name: `w:author` and `author` are both `author`. */
const localName = (name: string): string =>
  name.slice(name.lastIndexOf(":") + 1);

const isBytes = (values: readonly unknown[]): values is number[] =>
  values.length > 0 &&
  values.every(
    (value) =>
      typeof value === "number" &&
      Number.isInteger(value) &&
      value >= 0 &&
      value <= 255,
  );

/** The encodings a part's markup is read in. */
type MarkupEncoding = "utf-8" | "utf-16le" | "utf-16be";

/**
 * What a part's first bytes say its encoding is, as XML 1.0 (Appendix F)
 * reads them: a byte-order mark, or a declaration's opening `<?` in a wider
 * encoding. `undefined` is an encoding this helper does not read (four-byte
 * or EBCDIC). Bytes that match none are UTF-8, as a DOCX reader decodes a
 * part. Longer signatures come first: `FF FE 00 00` is not UTF-16.
 */
const ENCODING_SIGNATURES: readonly {
  bytes: readonly number[];
  encoding: MarkupEncoding | undefined;
}[] = [
  { bytes: [0x00, 0x00, 0xfe, 0xff], encoding: undefined },
  { bytes: [0xff, 0xfe, 0x00, 0x00], encoding: undefined },
  { bytes: [0x00, 0x00, 0xff, 0xfe], encoding: undefined },
  { bytes: [0xfe, 0xff, 0x00, 0x00], encoding: undefined },
  { bytes: [0x00, 0x00, 0x00, 0x3c], encoding: undefined },
  { bytes: [0x3c, 0x00, 0x00, 0x00], encoding: undefined },
  { bytes: [0x00, 0x00, 0x3c, 0x00], encoding: undefined },
  { bytes: [0x00, 0x3c, 0x00, 0x00], encoding: undefined },
  { bytes: [0x4c, 0x6f, 0xa7, 0x94], encoding: undefined },
  { bytes: [0xef, 0xbb, 0xbf], encoding: "utf-8" },
  { bytes: [0xfe, 0xff], encoding: "utf-16be" },
  { bytes: [0xff, 0xfe], encoding: "utf-16le" },
  { bytes: [0x00, 0x3c, 0x00, 0x3f], encoding: "utf-16be" },
  { bytes: [0x3c, 0x00, 0x3f, 0x00], encoding: "utf-16le" },
];

/** The names a declaration may give each encoding, lower-cased. */
const DECLARED_NAMES = {
  "utf-8": ["utf-8"],
  "utf-16le": ["utf-16", "utf-16le"],
  "utf-16be": ["utf-16", "utf-16be"],
} as const satisfies Record<MarkupEncoding, readonly string[]>;

const DECLARED_ENCODING =
  /^\uFEFF?<\?xml\s[^?]*?\bencoding\s*=\s*(["'])(.*?)\1/u;

/**
 * A part's bytes as text, or `undefined` when they are in an encoding this
 * helper does not read, do not decode in the one they signal, or declare
 * another.
 */
const decodePart = (bytes: Uint8Array): string | undefined => {
  const signature = ENCODING_SIGNATURES.find((candidate) =>
    candidate.bytes.every((byte, index) => bytes[index] === byte),
  );
  const encoding = signature === undefined ? "utf-8" : signature.encoding;
  if (encoding === undefined) return undefined;
  const decoded = Result.try(() =>
    decodeText(bytes, { encoding, fatal: true }),
  );
  if (decoded.isErr()) return undefined;
  const declared = DECLARED_ENCODING.exec(decoded.value)?.[2]?.toLowerCase();
  const names: readonly string[] = DECLARED_NAMES[encoding];
  return declared === undefined || names.includes(declared)
    ? decoded.value
    : undefined;
};

/**
 * The author names a batch writes, and whether they are all of them.
 * `opaque`: the batch carries markup that could not be read, which may name
 * authors the list lacks; a host that vouches for authorship refuses it.
 */
export type CanonicalBatchAuthors = {
  authors: ReadonlySet<string>;
  listing: "complete" | "opaque";
};

/**
 * Every author name a batch writes into the document: the stamps of the
 * tracked changes and comments it makes, and the attribution its content
 * carries (a paste keeps the authors of the tracked changes and comments it
 * copies; an undo restores the attribution it took away).
 *
 * The walk reads modeled authors and preserved attributes, verbatim XML
 * fields, and XML part bytes. A malformed markup fragment or unreadable XML
 * part makes the listing `opaque`.
 */
export const listBatchAuthors = (
  batch: DocumentBatch,
): CanonicalBatchAuthors => {
  const authors = new Set<string>();
  let listing: CanonicalBatchAuthors["listing"] = "complete";
  const visitElement = (element: XmlElement): void => {
    for (const [name, value] of Object.entries(element.attributes ?? {}))
      if (localName(name) === AUTHOR && value !== undefined)
        authors.add(String(value));
    for (const child of element.elements ?? []) visitElement(child);
  };
  const readMarkup = (markup: string, fragment: boolean): void => {
    // An attribute's name is never escaped: without the word, no author.
    // NULs are dropped first, so a name spelt in a wider encoding than the
    // text was read in still counts (and XML with a NUL never reads).
    if (!markup.replaceAll("\0", "").includes(AUTHOR)) return;
    const read = readXml(fragment ? `<fragment>${markup}</fragment>` : markup, {
      conformance: "well-formed",
    });
    if (read.status === "rejected") listing = "opaque";
    else visitElement(read.value);
  };
  const visit = (value: unknown, key: string | undefined): void => {
    if (typeof value === "string") {
      if (key !== undefined && localName(key) === AUTHOR) authors.add(value);
      else if (key === "xml" || key?.endsWith("Xml")) readMarkup(value, true);
      return;
    }
    if (typeof value !== "object" || value === null) return;
    if (Array.isArray(value)) {
      for (const item of value) visit(item, key);
      return;
    }
    const fields = new Map(Object.entries(value));
    const mime = fields.get("contentType") ?? fields.get("mimeType");
    const path = fields.get("path");
    const data = fields.get("data");
    if (
      Array.isArray(data) &&
      ((typeof mime === "string" && /[+/]xml(?:;|$)/iu.test(mime)) ||
        (typeof path === "string" && /\.(?:xml|rels)$/iu.test(path)))
    ) {
      const text = isBytes(data) ? decodePart(new Uint8Array(data)) : undefined;
      if (text === undefined) listing = "opaque";
      else readMarkup(text, false);
    }
    const name = fields.get("name");
    const kept = fields.get("value");
    if (
      typeof name === "string" &&
      localName(name) === AUTHOR &&
      typeof kept === "string"
    )
      authors.add(kept);
    const opening = fields.get("openingXml");
    const closing = fields.get("closingXml");
    if (typeof opening === "string" && typeof closing === "string") {
      readMarkup(opening + closing, true);
      fields.delete("openingXml");
      fields.delete("closingXml");
    }
    if (key === "revision" || key === "info") {
      const author = fields.get(AUTHOR);
      if (typeof author === "string") {
        authors.add(serializedTrackedChangeAuthor(author));
        fields.delete(AUTHOR);
      }
    }
    fields.delete("data");
    for (const [field, child] of fields) visit(child, field);
  };
  for (const op of batch.ops) {
    if (op.type === DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES) {
      visit(op.resources, undefined);
      for (const changes of [op.media, op.copiedParts])
        for (const entry of changes?.entries ?? [])
          visit(entry.next, undefined);
      continue;
    }
    for (const [field, value] of Object.entries(op))
      if (field !== "expected") visit(value, field);
  }
  return { authors, listing };
};

export type LeadCanonicalRoomOptions = {
  /** Revision 0: the document a canonical session reads from the room's DOCX. */
  document: Document;
  store: CanonicalRoomStore;
  /** How many ids one lease block holds, per kind; the same for every host of a room. */
  idBlockSizes?: IdLeaseState["blockSizes"];
  /** Send a frame to the peer its `to` names, or to every peer without one. */
  send(frame: CanonicalRoomFrame): void;
  /** Decide on each request from `peer` (the `from` it came with); every one is admitted by default. */
  admit?: (
    peer: string,
    request: CanonicalRoomRequest,
  ) => CanonicalRoomAdmission;
  /** The host stopped serving on its own: the store refused an append or failed. */
  onStop?: (error: CanonicalRoomHostError) => void;
  /** A request was dropped or its preparation failed. */
  onError?: (error: CanonicalRoomHostError) => void;
};

export type CanonicalRoomLeader = {
  readonly term: number;
  /**
   * The head revision of the stored batches: a batch sequenced but not yet
   * stored does not count, so a peer told this head never waits for one the
   * store may refuse.
   */
  readonly headRev: number;
  /** False once the host stepped down or was stopped. */
  readonly serving: boolean;
  /**
   * Handle a frame from the peer it names in `from`: answer `discover`,
   * sequence `submit`, catch up on `catchUp`, lease on `lease`. Frames of
   * another term, and every other kind, are ignored. A host that knows its
   * peers overwrites `from` with its own name for the sender first.
   */
  receive(frame: CanonicalRoomFrame): void;
  /** Serve no more; nothing queued is answered. */
  stop(): void;
};

/**
 * Take a room over and serve its authority: every frame the host sends goes
 * through `send`. Resolves once the authority is rebuilt from the store;
 * the caller then announces it to its peers, a `leader` frame with its term
 * and head revision.
 */
export const leadCanonicalRoom = async ({
  document,
  store,
  idBlockSizes,
  send,
  admit = () => ({ type: "admit" }),
  onStop = () => {},
  onError = () => {},
}: LeadCanonicalRoomOptions): Promise<
  Result<CanonicalRoomLeader, CanonicalRoomHostError>
> => {
  readerCapturesIn(document);
  const taken = await Result.tryPromise({
    try: () => store.takeOver(),
    catch: (error: unknown) => error,
  });
  if (taken.isErr())
    return Result.err(
      hostError(
        "storeUnavailable",
        "The room's store could not be taken over.",
        taken.error,
      ),
    );
  const { term, records } = taken.value;
  // Every record replays before the first request is taken.
  const restored = restoreCanonicalRoomAuthority({
    document,
    records,
    ...(idBlockSizes === undefined ? {} : { idBlockSizes }),
  });
  if (restored.isErr())
    return Result.err(
      hostError("restoreFailed", restored.error.message, restored.error),
    );
  const authority = restored.value;
  let stored = records.length;
  let storedHeadRev = authority.headRev;
  let serving = true;
  const stepDown = (error: CanonicalRoomHostError): void => {
    if (!serving) return;
    serving = false;
    onStop(error);
  };
  let work = Promise.resolve();
  const runWhileServing = async (task: () => Promise<void>): Promise<void> => {
    if (!serving) return;
    const completed = await Result.tryPromise({
      try: task,
      catch: (error: unknown) => error,
    });
    if (completed.isErr())
      stepDown(
        hostError(
          "taskFailed",
          "A room request could not finish.",
          completed.error,
        ),
      );
  };
  /** Run one request at a time, in arrival order, while serving. */
  const serially = (task: () => Promise<void>): void => {
    work = work.then(() => runWhileServing(task));
  };

  /** Append `records` durably; a host that cannot stops unanswered. */
  const append = async (
    added: readonly CanonicalRoomRecord[],
  ): Promise<boolean> => {
    if (!serving) return false;
    if (added.length === 0) return true;
    const appended = await Result.tryPromise({
      try: () => store.append({ term, fromSeq: stored, records: added }),
      catch: (error: unknown) => error,
    });
    if (!serving) return false;
    if (appended.isErr()) {
      stepDown(
        hostError(
          "storeUnavailable",
          "The room's store could not be written.",
          appended.error,
        ),
      );
      return false;
    }
    if (appended.value.isErr()) {
      const { reason } = appended.value.error;
      stepDown(
        hostError(
          reason,
          reason === "staleTerm"
            ? "A later host took the room over."
            : "The room's store does not hold the records this host counted.",
        ),
      );
      return false;
    }
    stored += added.length;
    storedHeadRev = authority.headRev;
    return true;
  };

  const report = (error: CanonicalRoomHostError) => {
    reportRoomError(() => onError(error));
  };
  const submit = async (from: string, value: unknown): Promise<void> => {
    const batch = validateDocumentBatch(value);
    if (batch.isErr()) {
      report(hostError("invalidRequest", batch.error.message, batch.error));
      return;
    }
    const admission = admit(from, { type: "submit", batch: batch.value });
    if (!serving) return;
    if (admission.type === "refuse") {
      send({
        type: "answer",
        term,
        to: from,
        outcome: encodeRoomSubmission({
          type: "reject",
          opId: batch.value.opId,
          headRev: authority.headRev,
          reason: new BatchRejection({
            reason: BATCH_REJECTION_REASONS.NOT_ADMITTED,
            message: admission.message,
          }),
        }),
      });
      return;
    }
    const { answer, records: added } = authority.submit(batch.value);
    if (!(await append(added)) || !serving) return;
    const batches = added.flatMap((record) =>
      record.type === "sequenced" ? [record.batch] : [],
    );
    if (batches.length > 0) send({ type: "sequenced", term, batches });
    if (!serving) return;
    send({
      type: "answer",
      term,
      to: from,
      outcome: encodeRoomSubmission(answer),
    });
    if (answer.type === "reject" && answer.reason.cause !== undefined)
      report(hostError("submissionFailed", answer.reason.message));
  };

  const lease = async (
    frame: Extract<CanonicalRoomFrame, { type: "lease" }>,
  ): Promise<void> => {
    const { from, request, actor, kind } = frame;
    if (actor.length === 0 || request.length === 0) {
      report(
        hostError(
          "invalidRequest",
          "A lease request requires an actor and id.",
        ),
      );
      return;
    }
    const admission = admit(from, {
      type: "lease",
      actor,
      ...(kind === undefined ? {} : { kind }),
    });
    if (!serving) return;
    const answered = (() => {
      if (admission.type === "refuse") {
        const refusal = Result.err(
          new IdLeaseRefusal({
            reason: ID_LEASE_REFUSAL_REASONS.NOT_ADMITTED,
            message: admission.message,
            ...(kind === undefined ? {} : { kind }),
          }),
        );
        return {
          records: [],
          wire:
            kind === undefined
              ? encodeLeaseGrant(refusal)
              : encodeLeaseRenewal(refusal),
        };
      }
      if (kind === undefined) {
        const granted = authority.grantIdLease(actor);
        return {
          records: granted.records,
          wire: encodeLeaseGrant(granted.answer),
        };
      }
      const renewed = authority.renewIdLease({ actor, kind, request });
      return {
        records: renewed.records,
        wire: encodeLeaseRenewal(renewed.answer),
      };
    })();
    if (!(await append(answered.records)) || !serving) return;
    send({
      type: "leaseAnswer",
      term,
      to: from,
      request,
      answer: answered.wire,
    });
  };

  const receive = (frame: CanonicalRoomFrame): void => {
    if (!serving) return;
    switch (frame.type) {
      case "discover":
        send({ type: "leader", term, headRev: storedHeadRev });
        return;
      case "submit":
        if (frame.term === term)
          serially(() => submit(frame.from, frame.batch));
        return;
      case "catchUp":
        if (frame.term === term)
          serially(() => {
            send({
              type: "sequenced",
              term,
              to: frame.from,
              batches: authority.journal.slice(frame.afterRev),
            });
            return Promise.resolve();
          });
        return;
      case "lease":
        if (frame.term === term) serially(() => lease(frame));
        return;
      case "leader":
      case "answer":
      case "sequenced":
      case "leaseAnswer":
      case "presence":
      case "presenceQuery":
        return;
      default: {
        const exhaustive: never = frame;
        return exhaustive;
      }
    }
  };

  return Result.ok({
    term,
    get headRev() {
      return storedHeadRev;
    },
    get serving() {
      return serving;
    },
    receive,
    stop: () => {
      serving = false;
    },
  });
};

/** The one peer a frame is for, or undefined when it is for every peer. */
const addressee = (frame: CanonicalRoomFrame): string | undefined => {
  switch (frame.type) {
    case "answer":
    case "sequenced":
    case "leaseAnswer":
      return frame.to;
    case "discover":
    case "leader":
    case "submit":
    case "catchUp":
    case "lease":
    case "presence":
    case "presenceQuery":
      return undefined;
    default: {
      const exhaustive: never = frame;
      return exhaustive;
    }
  }
};

/** The server's end of one peer's connection. */
export type CanonicalRoomPeerSocket = {
  send(text: string): void;
  /** Close the connection; the peer reconnects to the room's next host. */
  close(): void;
};

/** A peer attached to a served room. */
export type CanonicalRoomAttachment = {
  /** Hand the server a message the peer sent. */
  receive(text: string): void;
  /** The peer is gone: its presence is withdrawn. */
  detach(): void;
};

export type ServeCanonicalRoomOptions<Peer> = Omit<
  LeadCanonicalRoomOptions,
  "send" | "admit"
> & {
  /** Decide on each request from `peer`; every one is admitted by default. */
  admit?: (peer: Peer, request: CanonicalRoomRequest) => CanonicalRoomAdmission;
};

export type CanonicalRoomServer<Peer> = {
  readonly term: number;
  /** The head revision of the stored batches, as the leader's. */
  readonly headRev: number;
  readonly serving: boolean;
  /**
   * Attach one peer's connection, which is told the room's authority at
   * once. `peer` is the host's own value for it, handed back to `admit`.
   */
  attach(peer: Peer, socket: CanonicalRoomPeerSocket): CanonicalRoomAttachment;
  /** Serve no more and close every attached connection. */
  stop(): void;
};

/**
 * Serve a room to the peers a host attaches, one connection each, as
 * `leadCanonicalRoom` does, and relay their presence. The server names each
 * peer itself: a name a peer puts in a frame is never trusted. When the
 * host steps down it closes every connection, so the peers reconnect to the
 * room's next host.
 */
export const serveCanonicalRoom = async <Peer>({
  admit = () => ({ type: "admit" }),
  onStop = () => {},
  onError = () => {},
  ...options
}: ServeCanonicalRoomOptions<Peer>): Promise<
  Result<CanonicalRoomServer<Peer>, CanonicalRoomHostError>
> => {
  type Attached = {
    name: string;
    peer: Peer;
    socket: CanonicalRoomPeerSocket;
    presence: unknown;
  };
  const attached = new Map<string, Attached>();

  const closeSocket = (socket: CanonicalRoomPeerSocket) =>
    Result.try(() => socket.close());
  const reportSocket = (message: string, cause: unknown): void =>
    onError(hostError("socketUnavailable", message, cause));
  const detach = (connection: Attached): void => {
    const { name, presence } = connection;
    if (attached.get(name) !== connection) return;
    attached.delete(name);
    if (presence === null) return;
    sendFrame({ type: "presence", from: name, state: null });
  };
  const sendTo = (connection: Attached, frame: CanonicalRoomFrame): void => {
    const sent = Result.try(() =>
      connection.socket.send(encodeRoomFrame(frame)),
    );
    if (sent.isOk()) return;
    detach(connection);
    const closed = closeSocket(connection.socket);
    if (closed.isErr())
      reportSocket("A peer socket could not be closed.", closed.error);
    reportSocket("A peer message could not be sent.", sent.error);
  };
  const sendFrame = (frame: CanonicalRoomFrame): void => {
    const to = addressee(frame);
    if (to !== undefined) {
      const connection = attached.get(to);
      if (connection !== undefined) sendTo(connection, frame);
      return;
    }
    for (const connection of attached.values()) sendTo(connection, frame);
  };
  const closeAll = (): void => {
    const connections = [...attached.values()];
    attached.clear();
    const closed = connections.map(({ socket }) => closeSocket(socket));
    for (const result of closed)
      if (result.isErr())
        reportSocket("A peer socket could not be closed.", result.error);
  };

  const led = await leadCanonicalRoom({
    ...options,
    send: sendFrame,
    admit: (name, request) => {
      const connection = attached.get(name);
      // A request from a peer that left is answered to nobody.
      return connection === undefined
        ? { type: "refuse", message: "The peer left the room." }
        : admit(connection.peer, request);
    },
    onStop: (error) => {
      try {
        closeAll();
      } finally {
        onStop(error);
      }
    },
    onError,
  });
  if (led.isErr()) return Result.err(led.error);
  const leader = led.value;

  const relayPresence = (
    name: string,
    connection: Attached,
    state: unknown,
  ): void => {
    if (
      state !== null &&
      admit(connection.peer, { type: "presence", state }).type === "refuse"
    )
      return;
    connection.presence = state;
    for (const [other, peer] of attached)
      if (other !== name) sendTo(peer, { type: "presence", from: name, state });
  };

  const attach = (
    peer: Peer,
    socket: CanonicalRoomPeerSocket,
  ): CanonicalRoomAttachment => {
    const name = crypto.randomUUID();
    const connection: Attached = { name, peer, socket, presence: null };
    if (!leader.serving) {
      const closed = closeSocket(socket);
      if (closed.isErr())
        reportSocket("A peer socket could not be closed.", closed.error);
      return { receive: () => {}, detach: () => {} };
    }
    attached.set(name, connection);
    sendTo(connection, {
      type: "leader",
      term: leader.term,
      headRev: leader.headRev,
    });
    return {
      receive: (text) => {
        if (attached.get(name) !== connection) return;
        const frame = decodeRoomFrame(text);
        if (frame === undefined) {
          onError(
            hostError("invalidRequest", "A peer's message is malformed."),
          );
          return;
        }
        switch (frame.type) {
          case "discover":
            sendTo(connection, {
              type: "leader",
              term: leader.term,
              headRev: leader.headRev,
            });
            return;
          case "submit":
          case "catchUp":
          case "lease":
            leader.receive({ ...frame, from: name });
            return;
          case "presence":
            relayPresence(name, connection, frame.state);
            return;
          case "presenceQuery":
            for (const [other, { presence }] of attached)
              if (other !== name && presence !== null)
                sendTo(connection, {
                  type: "presence",
                  from: other,
                  state: presence,
                });
            return;
          case "leader":
          case "answer":
          case "sequenced":
          case "leaseAnswer":
            return;
          default: {
            const exhaustive: never = frame;
            return exhaustive;
          }
        }
      },
      detach: () => detach(connection),
    };
  };

  return Result.ok({
    get term() {
      return leader.term;
    },
    get headRev() {
      return leader.headRev;
    },
    get serving() {
      return leader.serving;
    },
    attach,
    stop: () => {
      leader.stop();
      closeAll();
    },
  });
};
