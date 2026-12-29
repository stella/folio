import { Result, TaggedError, type TaggedErrorClass } from "better-result";
import * as v from "valibot";
import type { Awareness } from "y-protocols/awareness";
import type * as Y from "yjs";

import {
  ID_LEASE_KINDS,
  type IdLeaseKind,
  type IdLeaseState,
  readerCapturesIn,
  type SequencedBatch,
  validateDocumentBatch,
} from "@stll/docx-core/ops";

import type { Document } from "../types/document";
import { itemBefore } from "../utils/listItems";
import { runEveryStep } from "../utils/runEveryStep";
import type { CanonicalPresenceChannel } from "./canonicalPresence";
import {
  type CanonicalRoomRecord,
  decodeRoomRecord,
  restoreCanonicalRoomAuthority,
} from "./canonicalRoomAuthority";
import type {
  CanonicalRoomSubmission,
  CanonicalRoomTransport,
} from "./canonicalRoomTransport";
import {
  decodeLeaseGrant,
  decodeLeaseRenewal,
  decodeRoomSubmission,
  encodeLeaseGrant,
  encodeLeaseRenewal,
  encodeRoomSubmission,
  toWireJson,
  UNAVAILABLE_LEASE_ANSWER,
} from "./canonicalRoomWire";
import { reportRoomError } from "./reportRoomError";

/*
 * A canonical room carried by a Yjs document, for hosts that already sync
 * one (a y-websocket or Hocuspocus server). The document is a transport, not
 * the shared model: clients append submissions and lease requests to an
 * inbox array; one authority, which the host server runs
 * (`serveCanonicalYjsRoom`), sequences them, appends every record to a
 * journal array and answers each request in an answers map, keyed by actor
 * and operation id. Only the authority writes the journal: a client reads
 * an entry another Yjs client wrote as foreign, refuses it and reports it.
 *
 * This module touches the host's own Yjs document and awareness and imports
 * no Yjs code: core keeps no eager Yjs dependency.
 *
 * A room needs its authority. A serverless room (y-webrtc) has none: give it
 * one, a peer that is always present or a server that joins the room.
 *
 * The journal check compares Yjs client ids, and every Yjs client picks its
 * own: it catches a client that writes the journal by mistake, not one that
 * writes it under the authority's id on purpose. The room trusts its
 * participants. A host that does not trust a participant drops that
 * client's updates touching the journal, the answers or the room map before
 * it relays them.
 */

/** The Yjs client id the authority writes the journal under, unless the host picks another. */
export const CANONICAL_YJS_AUTHORITY = 0x46_4f_4c_49;

const INBOX = "folio.canonical.inbox";
const JOURNAL = "folio.canonical.journal";
const ANSWERS = "folio.canonical.answers";
const ROOM = "folio.canonical.room";
const SNAPSHOT_KEY = "snapshot";
/**
 * The awareness field a peer's presence travels in. A host that vouches for
 * its participants' identities overwrites the `user` each state names here.
 */
export const CANONICAL_YJS_AWARENESS_FIELD = "folioCanonical";

const CanonicalYjsRoomErrorBase: TaggedErrorClass<"CanonicalYjsRoomError"> =
  TaggedError("CanonicalYjsRoomError");

/**
 * What went wrong in a Yjs room. `snapshotMismatch`: the room was seeded
 * from another DOCX. `restoreFailed`: the journal does not rebuild the
 * room's sequencer. `foreignJournalEntry`: a client other than the authority
 * wrote the journal; the entry is refused and the room goes on.
 * `journalRewritten`: an authority entry was deleted. `journalConflict`: two
 * authority entries claim one revision. `invalidJournalEntry`: an authority
 * entry is malformed. `invalidInboxEntry`: the authority could not read a
 * request and dropped it. `invalidAnswer`: an answer is malformed. A client
 * stops following the room on every reason but `foreignJournalEntry` and
 * `invalidAnswer`. On `submissionFailed` the request was refused and the host
 * can keep serving. On `authorityStopped` restore the authority from the journal.
 */
export class CanonicalYjsRoomError extends CanonicalYjsRoomErrorBase<{
  message: string;
  reason:
    | "legacyProseMirrorRoom"
    | "snapshotMismatch"
    | "restoreFailed"
    | "foreignJournalEntry"
    | "journalRewritten"
    | "journalConflict"
    | "invalidJournalEntry"
    | "invalidInboxEntry"
    | "submissionFailed"
    | "authorityStopped"
    | "invalidAnswer";
  cause?: unknown;
}> {}

const yjsRoomError = (
  reason: CanonicalYjsRoomError["reason"],
  message: string,
  cause?: unknown,
) =>
  new CanonicalYjsRoomError({
    reason,
    message,
    ...(cause === undefined ? {} : { cause }),
  });

const NAME = v.pipe(v.string(), v.minLength(1));
const INBOX_ENTRY = v.variant("type", [
  v.object({ type: v.literal("submit"), batch: v.unknown() }),
  v.object({
    type: v.literal("lease"),
    actor: NAME,
    request: NAME,
    kind: v.exactOptional(v.picklist(Object.values(ID_LEASE_KINDS))),
  }),
]);
type InboxEntry = v.InferOutput<typeof INBOX_ENTRY>;
const SUBMITTED = v.object({
  type: v.literal("submit"),
  batch: v.object({ actor: v.string(), opId: v.string() }),
});

const submitKey = (actor: string, opId: string) =>
  JSON.stringify(["submit", actor, opId]);
const leaseKey = (actor: string, request: string) =>
  JSON.stringify(["lease", actor, request]);

type RoomTypes = {
  inbox: Y.Array<unknown>;
  journal: Y.Array<unknown>;
  answers: Y.Map<unknown>;
  room: Y.Map<unknown>;
};
const roomTypes = (doc: Y.Doc): RoomTypes => ({
  inbox: doc.getArray(INBOX),
  journal: doc.getArray(JOURNAL),
  answers: doc.getMap(ANSWERS),
  room: doc.getMap(ROOM),
});

/** The live items of an array, in order. */
const itemsOf = (array: Y.Array<unknown>): Y.Item[] => {
  const items: Y.Item[] = [];
  for (let item = array._start; item !== null; item = item.right)
    items.push(item);
  return items;
};
/** The values an item holds, if it is a live entry. */
const valuesOf = (item: Y.Item): readonly unknown[] =>
  item.deleted || !item.countable ? [] : item.content.getContent();

const authorityAnswers = (answers: Y.Map<unknown>, authority: number) => {
  const read = (key: string) => {
    const item = answers._map.get(key);
    return item?.id.client === authority ? valuesOf(item).at(0) : undefined;
  };
  const submission = (key: string, opId: string) => {
    const answer = decodeRoomSubmission(read(key));
    return answer?.opId === opId && answer.type !== "disconnected"
      ? answer
      : undefined;
  };
  return { read, submission };
};

/** Once per mixed opening. Read doc.getXmlFragment("prosemirror"). Custom names are not detected. */
type RoomNotice = { type: "olderTextPresent" };

// A decoded root can still be untyped. Inspect live items without creating a fragment.
const hasOlderText = (doc: Y.Doc) =>
  (doc.share.get("prosemirror")?._length ?? 0) > 0;

const legacyRoomError = (doc: Y.Doc, seeded: unknown, entries: number) => {
  if (seeded !== undefined || entries || !hasOlderText(doc)) return undefined;
  return yjsRoomError("legacyProseMirrorRoom", "Use a ProseMirror reader.");
};

export type ServeCanonicalYjsRoomOptions = {
  /** The server's copy of the room's Yjs document, with its stored state loaded. */
  doc: Y.Doc;
  /** `canonicalSnapshotId` of the DOCX the room was seeded from. */
  snapshot: string;
  /** Revision 0: the document a canonical session reads from that DOCX. */
  document: Document;
  idBlockSizes?: IdLeaseState["blockSizes"];
  /** The Yjs client id the journal is written under; the clients name the same. */
  authority?: number;
  onNotice?: (notice: RoomNotice) => void;
  onError?: (error: CanonicalYjsRoomError) => void;
};

export type CanonicalYjsAuthority = {
  readonly document: Document;
  readonly headRev: number;
  readonly journal: readonly SequencedBatch[];
  /** Stop answering; the document keeps what was written. */
  stop(): void;
};

export type ReadCanonicalYjsJournalOptions = {
  /** A copy of the room's Yjs document, such as one a stored update restores. */
  doc: Y.Doc;
  /** `canonicalSnapshotId` of the DOCX the journal is replayed over. */
  snapshot: string;
  /** The Yjs client id the room's authority writes under. */
  authority?: number;
};

/**
 * The batches a room's authority sequenced, in revision order: what a server
 * replays over the room's base DOCX (`FolioDocxReviewer.applyRoomJournal`) to
 * save the room. Entries another client wrote are not the authority's and
 * are left out, as every peer leaves them out.
 */
export const readCanonicalYjsJournal = ({
  doc,
  snapshot,
  authority = CANONICAL_YJS_AUTHORITY,
}: ReadCanonicalYjsJournalOptions): Result<
  SequencedBatch[],
  CanonicalYjsRoomError
> => {
  const { journal, room } = roomTypes(doc);
  const seeded = room.get(SNAPSHOT_KEY);
  if (seeded !== undefined && seeded !== snapshot)
    return Result.err(
      yjsRoomError(
        "snapshotMismatch",
        "The room was seeded from another document.",
      ),
    );
  const legacy = legacyRoomError(doc, seeded, journal.length);
  if (legacy) return Result.err(legacy);
  const batches: SequencedBatch[] = [];
  for (const item of itemsOf(journal)) {
    if (item.id.client !== authority) continue;
    for (const value of valuesOf(item)) {
      const record = decodeRoomRecord(value);
      if (record === undefined)
        return Result.err(
          yjsRoomError(
            "invalidJournalEntry",
            "An authority journal entry is malformed.",
          ),
        );
      if (record.type === "sequenced") batches.push(record.batch);
    }
  }
  return Result.ok(batches);
};

/**
 * Run a room's authority on the host server's copy of its Yjs document. It
 * rebuilds the sequencer from the journal's authority entries, then takes
 * every request in the inbox, in order: sequences a submission, leases ids,
 * and in one transaction appends the records, writes the answer and removes
 * the request. The host persists the document's updates before it sends
 * them on, so a restarted authority finds every entry a client saw.
 */
export const serveCanonicalYjsRoom = ({
  doc,
  snapshot,
  document,
  idBlockSizes,
  authority = CANONICAL_YJS_AUTHORITY,
  onNotice,
  onError = () => {},
}: ServeCanonicalYjsRoomOptions): Result<
  CanonicalYjsAuthority,
  CanonicalYjsRoomError
> => {
  readerCapturesIn(document);
  const { inbox, journal, answers, room } = roomTypes(doc);
  const stored = authorityAnswers(answers, authority);
  const seeded = room.get(SNAPSHOT_KEY);
  if (seeded !== undefined && seeded !== snapshot)
    return Result.err(
      yjsRoomError(
        "snapshotMismatch",
        "The room was seeded from another document.",
      ),
    );
  const legacy = legacyRoomError(doc, seeded, journal.length);
  if (legacy) return Result.err(legacy);
  const records = itemsOf(journal).flatMap((item) =>
    item.id.client === authority ? valuesOf(item) : [],
  );
  const restored = restoreCanonicalRoomAuthority({
    document,
    records,
    ...(idBlockSizes === undefined ? {} : { idBlockSizes }),
  });
  if (restored.isErr())
    return Result.err(
      yjsRoomError("restoreFailed", restored.error.message, restored.error),
    );
  const sequencer = restored.value;
  const origin = { serveCanonicalYjsRoom: true };
  // Yjs gives a document a new client id when another client's update
  // touches its own; the journal is always written under the authority's.
  const write = (change: () => void): void => {
    doc.clientID = authority;
    doc.transact(change, origin);
  };
  const append = (added: readonly CanonicalRoomRecord[]): void => {
    if (added.length > 0)
      journal.push(added.map((record) => toWireJson(record)));
  };

  /** Answers one request, or returns why it was refused. */
  const take = (value: unknown): CanonicalYjsRoomError | undefined => {
    const parsed = v.safeParse(INBOX_ENTRY, value);
    if (!parsed.success)
      return yjsRoomError("invalidInboxEntry", "An inbox entry is malformed.");
    const entry: InboxEntry = parsed.output;
    switch (entry.type) {
      case "submit": {
        const batch = validateDocumentBatch(entry.batch);
        if (batch.isErr())
          return yjsRoomError(
            "invalidInboxEntry",
            batch.error.message,
            batch.error,
          );
        // An interrupted drain can leave answered requests in the inbox.
        // The journal remembers accepted submissions but omits refusals.
        const key = submitKey(batch.value.actor, batch.value.opId);
        if (stored.submission(key, batch.value.opId)) return undefined;
        const { answer, records: added } = sequencer.submit(batch.value);
        append(added);
        answers.set(key, toWireJson(encodeRoomSubmission(answer)));
        return answer.type === "reject" && answer.reason.cause !== undefined
          ? yjsRoomError("submissionFailed", answer.reason.message)
          : undefined;
      }
      case "lease": {
        const { actor, request, kind } = entry;
        const key = leaseKey(actor, request);
        const decode =
          kind === undefined ? decodeLeaseGrant : decodeLeaseRenewal;
        if (decode(stored.read(key))) return undefined;
        if (kind === undefined) {
          const granted = sequencer.grantIdLease(actor);
          append(granted.records);
          answers.set(key, toWireJson(encodeLeaseGrant(granted.answer)));
          return undefined;
        }
        const renewed = sequencer.renewIdLease({ actor, kind, request });
        append(renewed.records);
        answers.set(key, toWireJson(encodeLeaseRenewal(renewed.answer)));
        return undefined;
      }
      default: {
        const exhaustive: never = entry;
        return exhaustive;
      }
    }
  };

  let status: "idle" | "taking" | "stopped" = "idle";
  const drain = (): CanonicalYjsRoomError[] => {
    if (status !== "idle") return [];
    // The sequencer can move ahead of the journal if a write throws. Only
    // a restored authority can safely take the remaining requests.
    status = "taking";
    const refused: CanonicalYjsRoomError[] = [];
    while (inbox.length > 0) {
      const entries = inbox.toArray();
      write(() => {
        for (const entry of entries) {
          const error = take(entry);
          if (error !== undefined) refused.push(error);
        }
        inbox.delete(0, entries.length);
      });
    }
    status = "idle";
    return refused;
  };
  const watchJournal = (event: Y.YArrayEvent<unknown>): void => {
    for (const item of event.changes.added) {
      if (item.id.client === authority) continue;
      for (const _ of valuesOf(item))
        onError(
          yjsRoomError(
            "foreignJournalEntry",
            `Yjs client ${item.id.client} wrote the journal.`,
          ),
        );
    }
  };

  const stop = () => {
    if (status === "stopped") return;
    status = "stopped";
    inbox.unobserve(takeInbox);
    journal.unobserve(watchJournal);
  };
  let started = false;
  const notify = (error: CanonicalYjsRoomError) => {
    if (started && error.reason === "invalidInboxEntry") onError(error);
    else reportRoomError(() => onError(error));
  };
  const takeInbox = () => {
    const drained = Result.try(drain);
    if (drained.isOk()) {
      runEveryStep(drained.value.map((error) => () => notify(error)));
      return undefined;
    }
    stop();
    const error = yjsRoomError(
      "authorityStopped",
      "Restore the room authority from its journal.",
    );
    notify(error);
    return error;
  };
  if (seeded === undefined) write(() => room.set(SNAPSHOT_KEY, snapshot));
  inbox.observe(takeInbox);
  journal.observe(watchJournal);
  const failure = takeInbox();
  started = true;
  if (failure !== undefined) return Result.err(failure);
  if (hasOlderText(doc))
    reportRoomError(() => onNotice?.({ type: "olderTextPresent" }));

  return Result.ok({
    get document() {
      return sequencer.document;
    },
    get headRev() {
      return sequencer.headRev;
    },
    get journal() {
      return sequencer.journal;
    },
    stop,
  });
};

/** A provider's connection state (y-websocket's `status`, for example). */
export type CanonicalYjsConnection = {
  readonly connected: boolean;
  /** Returns the unsubscribe. */
  onChange(listener: (connected: boolean) => void): () => void;
};

export type OpenCanonicalYjsRoomOptions = {
  /** This client's copy of the room's Yjs document. */
  doc: Y.Doc;
  /** `canonicalSnapshotId` of the DOCX this client opened. */
  snapshot: string;
  /** The Yjs client id the room's authority writes under. */
  authority?: number;
  /** Without one the room counts as connected throughout. */
  connection?: CanonicalYjsConnection;
  /** The provider's awareness, to carry presence. */
  awareness?: Awareness;
  onNotice?: (notice: RoomNotice) => void;
  onError?: (error: CanonicalYjsRoomError) => void;
};

export type CanonicalYjsRoom = CanonicalRoomTransport & {
  /** A terminal failure or a provisional legacy refusal until replay continues. */
  readonly error: CanonicalYjsRoomError | undefined;
  /** Stop reading and writing the document. */
  close(): void;
};

/** A late fragment alone leaves the tab open and empty until sync or a write attempt. Custom yXmlFragment names are not detected. */
export const openCanonicalYjsRoom = ({
  doc,
  snapshot,
  authority = CANONICAL_YJS_AUTHORITY,
  connection,
  awareness,
  onNotice,
  onError = () => {},
}: OpenCanonicalYjsRoomOptions): CanonicalYjsRoom => {
  const { inbox, journal, answers, room } = roomTypes(doc);
  const stored = authorityAnswers(answers, authority);
  const origin = { openCanonicalYjsRoom: true };
  const sequenced: SequencedBatch[] = [];
  const waiting = new Map<number, SequencedBatch>();
  const refused = new WeakSet<Y.Item>();
  const submissions = new Map<
    string,
    { opId: string; resolve: (outcome: CanonicalRoomSubmission) => void }
  >();
  const leaseRequests = new Map<string, (answer: unknown) => boolean>();
  const subscriptions = new Set<(batch: SequencedBatch) => void>();
  const connectionListeners = new Set<(connected: boolean) => void>();
  let failure: CanonicalYjsRoomError | undefined;
  let closed = false;
  const connected = () =>
    !closed && failure === undefined && (connection?.connected ?? true);

  const notifyConnection = (next: boolean): void =>
    runEveryStep([...connectionListeners].map((listen) => () => listen(next)));
  const loseConnection = (): void => {
    const lost = [...submissions];
    submissions.clear();
    subscriptions.clear();
    for (const [, { resolve, opId }] of lost)
      resolve({ type: "disconnected", opId });
    notifyConnection(false);
  };
  /** Answer every waiting lease call: no authority answer can reach it now. */
  const abandonLeases = (): void => {
    const unanswered = [...leaseRequests.values()];
    leaseRequests.clear();
    for (const answer of unanswered) answer(UNAVAILABLE_LEASE_ANSWER);
  };
  const fail = (error: CanonicalYjsRoomError): void => {
    if (failure !== undefined) return;
    const wasConnected = connected();
    failure = error;
    runEveryStep([
      () => onError(error),
      abandonLeases,
      () => {
        if (wasConnected) loseConnection();
      },
    ]);
  };

  let provisional: CanonicalYjsRoomError | undefined;
  let notified = false;
  const checkSnapshot = (complete = true): void => {
    if (closed || failure) return;
    const seeded = room.get(SNAPSHOT_KEY);
    if (seeded !== undefined && seeded !== snapshot)
      return fail(
        yjsRoomError(
          "snapshotMismatch",
          "The room was seeded from another document.",
        ),
      );
    const legacy = legacyRoomError(doc, seeded, journal.length);
    // A provider can deliver the fragment before the canonical update.
    if (legacy && complete) return fail(legacy);
    if (!legacy) provisional = undefined;
    if (!legacy && !notified && hasOlderText(doc)) {
      notified = true;
      reportRoomError(() => onNotice?.({ type: "olderTextPresent" }));
    }
  };

  /**
   * Record the entries' batches. What the host and the subscribers hear of
   * them waits in `reports`, so none of them can interrupt the recording.
   */
  const recordEntries = (
    items: Iterable<Y.Item>,
    reports: (() => void)[],
  ): void => {
    for (const item of items) {
      if (failure !== undefined) return;
      const values = valuesOf(item);
      if (values.length === 0) continue;
      if (item.id.client !== authority) {
        if (refused.has(item)) continue;
        refused.add(item);
        for (const _ of values)
          reports.push(() =>
            onError(
              yjsRoomError(
                "foreignJournalEntry",
                `Yjs client ${item.id.client} wrote the journal; its entry is refused.`,
              ),
            ),
          );
        continue;
      }
      for (const value of values) {
        const record = decodeRoomRecord(value);
        if (record === undefined) {
          fail(
            yjsRoomError(
              "invalidJournalEntry",
              "A journal entry is malformed.",
            ),
          );
          return;
        }
        if (record.type === "leased") continue;
        const { batch } = record;
        const known =
          itemBefore(sequenced, batch.revision) ?? waiting.get(batch.revision);
        if (known !== undefined) {
          if (known.opId !== batch.opId)
            fail(
              yjsRoomError(
                "journalConflict",
                `Two journal entries claim revision ${batch.revision}.`,
              ),
            );
          continue;
        }
        waiting.set(batch.revision, batch);
      }
    }
    for (
      let next = waiting.get(sequenced.length + 1);
      next !== undefined && failure === undefined;
      next = waiting.get(sequenced.length + 1)
    ) {
      waiting.delete(next.revision);
      const batch = next;
      sequenced.push(batch);
      for (const listener of subscriptions)
        reports.push(() => {
          if (subscriptions.has(listener)) listener(batch);
        });
    }
  };
  const readEntries = (items: Iterable<Y.Item>): void => {
    const reports: (() => void)[] = [];
    runEveryStep([
      () => recordEntries(items, reports),
      () => runEveryStep(reports),
    ]);
  };

  const settle = (key: string): void => {
    const value = stored.read(key);
    if (value === undefined) return;
    const submission = submissions.get(key);
    if (submission !== undefined) {
      const outcome = stored.submission(key, submission.opId);
      if (outcome === undefined) {
        onError(yjsRoomError("invalidAnswer", "An answer is malformed."));
        return;
      }
      submissions.delete(key);
      submission.resolve(outcome);
      return;
    }
    const lease = leaseRequests.get(key);
    if (lease !== undefined && lease(value)) leaseRequests.delete(key);
    else if (lease !== undefined)
      onError(yjsRoomError("invalidAnswer", "A lease answer is malformed."));
  };

  const watchJournal = (event: Y.YArrayEvent<unknown>): void => {
    if (closed || failure !== undefined) return;
    for (const item of event.changes.deleted)
      if (item.id.client === authority) {
        fail(
          yjsRoomError("journalRewritten", "An authority entry was deleted."),
        );
        return;
      }
    readEntries(event.changes.added);
  };
  const watchAnswers = (event: Y.YMapEvent<unknown>): void => {
    if (closed) return;
    runEveryStep(
      [...event.keysChanged].map((key) => () => {
        if (typeof key === "string") settle(key);
      }),
    );
  };
  const watchRoom = () => reportRoomError(() => checkSnapshot(false));

  const mayWrite = () => {
    if (closed || failure) return false;
    const legacy = legacyRoomError(doc, room.get(SNAPSHOT_KEY), journal.length);
    if (legacy && !provisional) {
      provisional = legacy;
      abandonLeases();
      reportRoomError(() => onError(legacy));
    }
    return !legacy;
  };

  const requestLease = <T>(
    actor: string,
    kind: IdLeaseKind | undefined,
    decode: (answer: unknown) => T | undefined,
  ): Promise<T> =>
    new Promise((resolve) => {
      const answerLease = (answer: unknown): boolean => {
        const decoded = decode(answer);
        if (decoded === undefined) return false;
        resolve(decoded);
        return true;
      };
      if (!mayWrite()) {
        answerLease(UNAVAILABLE_LEASE_ANSWER);
        return;
      }
      const request = crypto.randomUUID();
      const key = leaseKey(actor, request);
      leaseRequests.set(key, answerLease);
      doc.transact(() => {
        inbox.push([
          {
            type: "lease",
            actor,
            request,
            ...(kind === undefined ? {} : { kind }),
          },
        ]);
      }, origin);
    });

  checkSnapshot(doc.isSynced);
  if (!doc.isSynced) mayWrite();
  readEntries(itemsOf(journal));
  journal.observe(watchJournal);
  answers.observe(watchAnswers);
  doc.on("beforeObserverCalls", watchRoom);
  doc.on("sync", checkSnapshot);
  const offConnection =
    connection?.onChange((next) => {
      if (closed || failure !== undefined) return;
      if (!next) {
        loseConnection();
        return;
      }
      notifyConnection(true);
    }) ?? (() => {});

  const presence: CanonicalPresenceChannel | undefined =
    awareness === undefined
      ? undefined
      : {
          publish: (state) => {
            if (mayWrite())
              awareness.setLocalStateField(
                CANONICAL_YJS_AWARENESS_FIELD,
                state,
              );
          },
          subscribe: (listener) => {
            const stateOf = (id: number): unknown =>
              awareness.getStates().get(id)?.[CANONICAL_YJS_AWARENESS_FIELD] ??
              null;
            const onChange = ({
              added,
              updated,
              removed,
            }: {
              added: number[];
              updated: number[];
              removed: number[];
            }): void => {
              for (const id of [...added, ...updated])
                if (id !== awareness.clientID)
                  listener(String(id), stateOf(id));
              for (const id of removed)
                if (id !== awareness.clientID) listener(String(id), null);
            };
            awareness.on("change", onChange);
            let subscribed = true;
            queueMicrotask(() => {
              if (!subscribed) return;
              for (const id of awareness.getStates().keys())
                if (id !== awareness.clientID)
                  listener(String(id), stateOf(id));
            });
            return () => {
              subscribed = false;
              awareness.off("change", onChange);
            };
          },
        };

  return {
    snapshot,
    get headRev() {
      return sequenced.length;
    },
    get connected() {
      return connected();
    },
    get error() {
      return failure ?? provisional;
    },
    ...(presence === undefined ? {} : { presence }),
    submit: (batch) => {
      if (!connected() || !mayWrite())
        return Promise.resolve({ type: "disconnected", opId: batch.opId });
      // What the authority would answer first, without the trip.
      const valid = validateDocumentBatch(batch);
      if (valid.isErr())
        return Promise.resolve({
          type: "reject",
          opId: batch.opId,
          reason: valid.error,
          headRev: sequenced.length,
        });
      const key = submitKey(batch.actor, batch.opId);
      return new Promise((resolve) => {
        const { opId } = batch;
        submissions.get(key)?.resolve({ type: "disconnected", opId });
        submissions.set(key, { opId, resolve });
        if (stored.submission(key, opId)) {
          queueMicrotask(() => settle(key));
          return;
        }
        // Submitted again after a disconnection: the request already waits.
        const queued = inbox.toArray().some((entry) => {
          const parsed = v.safeParse(SUBMITTED, entry);
          return (
            parsed.success &&
            parsed.output.batch.actor === batch.actor &&
            parsed.output.batch.opId === batch.opId
          );
        });
        if (!queued)
          doc.transact(() => {
            inbox.push([toWireJson({ type: "submit", batch: valid.value })]);
          }, origin);
      });
    },
    subscribe: (afterRev, onSequenced) => {
      if (!connected()) return () => {};
      subscriptions.add(onSequenced);
      const replay = sequenced.slice(afterRev);
      queueMicrotask(() => {
        if (!subscriptions.has(onSequenced)) return;
        for (const batch of replay) onSequenced(batch);
      });
      return () => {
        subscriptions.delete(onSequenced);
      };
    },
    onConnection: (listener) => {
      connectionListeners.add(listener);
      return () => {
        connectionListeners.delete(listener);
      };
    },
    grantIdLease: (actor) => requestLease(actor, undefined, decodeLeaseGrant),
    renewIdLease: (actor, kind) =>
      requestLease(actor, kind, decodeLeaseRenewal),
    close: () => {
      if (closed) return;
      const wasConnected = connected();
      if (awareness !== undefined)
        awareness.setLocalStateField(CANONICAL_YJS_AWARENESS_FIELD, null);
      closed = true;
      journal.unobserve(watchJournal);
      answers.unobserve(watchAnswers);
      doc.off("beforeObserverCalls", watchRoom);
      doc.off("sync", checkSnapshot);
      offConnection();
      abandonLeases();
      if (wasConnected) loseConnection();
    },
  };
};
