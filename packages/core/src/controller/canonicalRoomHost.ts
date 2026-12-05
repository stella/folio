import { Result, TaggedError, type TaggedErrorClass } from "better-result";

import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type DocumentBatch,
  ID_LEASE_REFUSAL_REASONS,
  type IdLeaseKind,
  IdLeaseRefusal,
  type IdLeaseState,
  validateDocumentBatch,
} from "@stll/docx-core/ops";
import { readXml, type XmlElement } from "@stll/docx-core/xml";

import type { Document } from "../types/document";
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
 * is malformed and was dropped unanswered.
 */
export class CanonicalRoomHostError extends CanonicalRoomHostErrorBase<{
  message: string;
  reason:
    | "storeUnavailable"
    | "restoreFailed"
    | "staleTerm"
    | "seqConflict"
    | "invalidRequest";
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
 * The walk needs no list of operation kinds or fields. A modelled
 * attribution is a field whose local name is `author`, or a kept attribute
 * (`preservedAttributes`) of that name. Any other string, document text
 * aside (which a save escapes), may be markup written back verbatim: when it
 * holds the word, it is read as XML and every attribute whose local name is
 * `author` is listed, in any namespace. So are a part's bytes (`data`), read
 * as text. Markup that does not read makes the listing `opaque`. A part's
 * compressed bytes (an embedded package) hold another document's
 * attribution, not this one's.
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
  const readMarkup = (markup: string): void => {
    // An attribute's name is never escaped: without the word, no author.
    if (!markup.includes(AUTHOR)) return;
    const read = readXml(markup, { conformance: "tolerant" });
    if (read.status === "rejected") listing = "opaque";
    else visitElement(read.value);
  };
  const visit = (value: unknown, key: string | undefined): void => {
    if (typeof value === "string") {
      if (key !== undefined && localName(key) === AUTHOR) authors.add(value);
      else if (key !== "text") readMarkup(value);
      return;
    }
    if (typeof value !== "object" || value === null) return;
    if (Array.isArray(value)) {
      if (key === "data" && isBytes(value))
        readMarkup(new TextDecoder().decode(new Uint8Array(value)));
      else for (const item of value) visit(item, undefined);
      return;
    }
    const fields = new Map(Object.entries(value));
    const name = fields.get("name");
    const kept = fields.get("value");
    if (
      typeof name === "string" &&
      localName(name) === AUTHOR &&
      typeof kept === "string"
    )
      authors.add(kept);
    for (const [field, child] of fields) visit(child, field);
  };
  visit(batch.ops, undefined);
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
  /** A request was dropped unanswered. */
  onError?: (error: CanonicalRoomHostError) => void;
};

export type CanonicalRoomLeader = {
  readonly term: number;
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
  let serving = true;
  let work = Promise.resolve();
  /** Run one request at a time, in arrival order, while serving. */
  const serially = (task: () => Promise<void>): void => {
    work = work.then(() => (serving ? task() : undefined));
  };

  const stepDown = (error: CanonicalRoomHostError): void => {
    if (!serving) return;
    serving = false;
    onStop(error);
  };

  /** Append `records` durably; a host that cannot stops unanswered. */
  const append = async (
    added: readonly CanonicalRoomRecord[],
  ): Promise<boolean> => {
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
    return true;
  };

  const submit = async (from: string, value: unknown): Promise<void> => {
    const batch = validateDocumentBatch(value);
    if (batch.isErr()) {
      onError(hostError("invalidRequest", batch.error.message, batch.error));
      return;
    }
    const admission = admit(from, { type: "submit", batch: batch.value });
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
    if (!(await append(added))) return;
    const batches = added.flatMap((record) =>
      record.type === "sequenced" ? [record.batch] : [],
    );
    if (batches.length > 0) send({ type: "sequenced", term, batches });
    send({
      type: "answer",
      term,
      to: from,
      outcome: encodeRoomSubmission(answer),
    });
  };

  const lease = async (
    frame: Extract<CanonicalRoomFrame, { type: "lease" }>,
  ): Promise<void> => {
    const { from, request, actor, kind } = frame;
    const admission = admit(from, {
      type: "lease",
      actor,
      ...(kind === undefined ? {} : { kind }),
    });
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
      const renewed = authority.renewIdLease(actor, kind);
      return {
        records: renewed.records,
        wire: encodeLeaseRenewal(renewed.answer),
      };
    })();
    if (!(await append(answered.records))) return;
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
        send({ type: "leader", term, headRev: authority.headRev });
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
      return authority.headRev;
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
    peer: Peer;
    socket: CanonicalRoomPeerSocket;
    presence: unknown;
  };
  const attached = new Map<string, Attached>();

  const sendTo = (connection: Attached, frame: CanonicalRoomFrame): void => {
    connection.socket.send(encodeRoomFrame(frame));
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
    for (const { socket } of connections) socket.close();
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
      closeAll();
      onStop(error);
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
    const connection: Attached = { peer, socket, presence: null };
    if (!leader.serving) {
      socket.close();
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
      detach: () => {
        if (attached.get(name) !== connection) return;
        attached.delete(name);
        if (connection.presence === null) return;
        for (const other of attached.values())
          sendTo(other, { type: "presence", from: name, state: null });
      },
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
