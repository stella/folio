import { Result, TaggedError, type TaggedErrorClass } from "better-result";

import { type IdLeaseState, readerCapturesIn } from "@stll/docx-core/ops";

import type { Document } from "../types/document";
import type { CanonicalPresenceChannel } from "./canonicalPresence";
import type { CanonicalRoomRecord } from "./canonicalRoomAuthority";
import { createCanonicalRoomClient } from "./canonicalRoomClient";
import {
  type CanonicalRoomHostError,
  type CanonicalRoomLeader,
  type CanonicalRoomStore,
  leadCanonicalRoom,
} from "./canonicalRoomHost";
import type { CanonicalRoomTransport } from "./canonicalRoomTransport";
import {
  type CanonicalRoomFrame,
  decodeRoomFrame,
  encodeRoomFrame,
} from "./canonicalRoomWire";

/*
 * A room shared by the tabs of one origin. The authority runs in exactly one
 * tab, the one holding the room's Web Lock; every tab, that one included,
 * reaches it over a BroadcastChannel. When the leading tab goes away the lock
 * passes to a waiting tab, which rebuilds the sequencer from the durable
 * journal (every record, in order) before it announces itself; clients then
 * count the old leader's unanswered submissions as lost to a disconnection,
 * and the controller submits them again under the same operation id.
 *
 * The leading tab serves the room with `leadCanonicalRoom`
 * (canonicalRoomHost.ts) over the journal; every tab is a client of it
 * through the frames of canonicalRoomWire.ts, as a socket transport is.
 */

/**
 * The durable store a room's leaders share, in this origin: what one leader
 * stored, the next one reads. A leader stores each record before it
 * broadcasts or answers anything that depends on it.
 */
export type CanonicalTabJournal = {
  /** The records stored so far, in order, and the last leadership term. */
  load(): Promise<{ records: readonly unknown[]; term: number }>;
  /** Store the term of a leader taking over; resolves once it is durable. */
  storeTerm(term: number): Promise<void>;
  /** Store records after the stored ones; resolves once they are durable. */
  append(records: readonly CanonicalRoomRecord[]): Promise<void>;
};

/** A message channel to every other tab of the room (a BroadcastChannel). */
export type CanonicalTabChannel = {
  post(message: string): void;
  /** Returns the unsubscribe. */
  onMessage(listener: (message: unknown) => void): () => void;
  close(): void;
};

/** What a tab room needs from the browser. */
export type CanonicalTabEnvironment = {
  openChannel(name: string): CanonicalTabChannel;
  /**
   * Run `lead` once this tab holds the exclusive lock `name`, and hold it
   * until `lead` settles or the tab goes away (`navigator.locks.request`).
   * Aborting `signal` gives up waiting. Settles once the lock is released or
   * the request is given up.
   */
  requestLock(
    name: string,
    signal: AbortSignal,
    lead: () => Promise<void>,
  ): Promise<void>;
};

/** BroadcastChannel and the Web Locks API, as a browser tab has them. */
export const browserTabEnvironment = (): CanonicalTabEnvironment => ({
  openChannel: (name) => {
    const channel = new BroadcastChannel(name);
    return {
      // oxlint-disable-next-line unicorn/require-post-message-target-origin -- a BroadcastChannel has no target origin
      post: (message) => channel.postMessage(message),
      onMessage: (listener) => {
        const onMessage = (event: MessageEvent) => listener(event.data);
        channel.addEventListener("message", onMessage);
        return () => channel.removeEventListener("message", onMessage);
      },
      close: () => channel.close(),
    };
  },
  requestLock: async (name, signal, lead) => {
    await navigator.locks.request(name, { signal }, lead);
  },
});

const CanonicalTabRoomErrorBase: TaggedErrorClass<"CanonicalTabRoomError"> =
  TaggedError("CanonicalTabRoomError");

/**
 * What went wrong in a tab room. `journalUnavailable`: the durable journal
 * could not be read or written; a leader that cannot store steps down
 * without answering. `restoreFailed`: the stored records do not rebuild the
 * room's sequencer. `lockUnavailable`: the tab could not ask for the room's
 * lock. `invalidMessage`: a message on the room's channel was malformed and
 * was ignored. On `submissionFailed` the request was refused and the tab can keep serving.
 */
export class CanonicalTabRoomError extends CanonicalTabRoomErrorBase<{
  message: string;
  reason:
    | "journalUnavailable"
    | "restoreFailed"
    | "lockUnavailable"
    | "submissionFailed"
    | "invalidMessage";
  cause?: unknown;
}> {}

export type CanonicalTabRoomOptions = {
  /** The room's name in this origin, for example the document's id. */
  room: string;
  /** `canonicalSnapshotId` of the DOCX every tab of the room opened. */
  snapshot: string;
  /** Revision 0: the document a canonical session reads from that DOCX. */
  document: Document;
  /** The durable journal every leader of the room reads and appends to. */
  journal: CanonicalTabJournal;
  /** How many ids one lease block holds, per kind; the same in every tab. */
  idBlockSizes?: IdLeaseState["blockSizes"];
  /** The browser by default. */
  environment?: CanonicalTabEnvironment;
  /**
   * How often a tab publishes its presence again, and a third of how long
   * a silent tab's presence is kept (a closed tab says goodbye, a crashed one
   * cannot). 0 publishes only on change and keeps presence until goodbye.
   */
  presenceRefreshMs?: number;
  onError?: (error: CanonicalTabRoomError) => void;
};

export type CanonicalTabRoom = CanonicalRoomTransport & {
  readonly presence: CanonicalPresenceChannel;
  /** Whether this tab runs the room's authority now. */
  readonly leading: boolean;
  /** Leave the room: lead no more, answer nothing more, say goodbye. */
  close(): void;
};

/** How a tab room reports what went wrong in its leader. */
const TAB_ROOM_REASONS = {
  storeUnavailable: "journalUnavailable",
  staleTerm: "journalUnavailable",
  seqConflict: "journalUnavailable",
  restoreFailed: "restoreFailed",
  invalidRequest: "invalidMessage",
  submissionFailed: "submissionFailed",
  taskFailed: "journalUnavailable",
  socketUnavailable: "invalidMessage",
} as const satisfies Record<
  CanonicalRoomHostError["reason"],
  CanonicalTabRoomError["reason"]
>;

/**
 * The journal as a room's store. The room's lock keeps a second leader
 * out while any append is in flight, so an append needs no fencing.
 */
const journalStore = (
  journal: CanonicalTabJournal,
  trackAppend: (write: Promise<void>) => void,
): CanonicalRoomStore => ({
  takeOver: async () => {
    const loaded = await journal.load();
    const term = loaded.term + 1;
    await journal.storeTerm(term);
    return { term, records: loaded.records };
  },
  append: async ({ records }) => {
    let finish: () => void = () => {};
    trackAppend(
      new Promise<void>((resolve) => {
        finish = resolve;
      }),
    );
    try {
      await journal.append(records);
    } finally {
      finish();
    }
    return Result.ok(undefined);
  },
});

const DEFAULT_PRESENCE_REFRESH_MS = 10_000;

/**
 * Join this tab to the room the same-origin tabs share. The tab runs the
 * room's authority while it holds the room's lock and is one of the room's
 * clients throughout.
 */
export const openCanonicalTabRoom = ({
  room,
  snapshot,
  document,
  journal,
  idBlockSizes,
  environment = browserTabEnvironment(),
  presenceRefreshMs = DEFAULT_PRESENCE_REFRESH_MS,
  onError = () => {},
}: CanonicalTabRoomOptions): CanonicalTabRoom => {
  readerCapturesIn(document);
  const name = `folio-canonical-room:${room}:${snapshot}`;
  const tab = crypto.randomUUID();
  const channel = environment.openChannel(name);
  const abort = new AbortController();
  let closed = false;

  const report = (
    reason: CanonicalTabRoomError["reason"],
    message: string,
    cause?: unknown,
  ): void =>
    onError(
      new CanonicalTabRoomError({
        reason,
        message,
        ...(cause === undefined ? {} : { cause }),
      }),
    );
  const reportHost = (error: CanonicalRoomHostError): void =>
    report(TAB_ROOM_REASONS[error.reason], error.message, error.cause);

  // Every frame also reaches this tab's own handlers: a channel never
  // delivers what it posted to itself.
  const send = (frame: CanonicalRoomFrame): void => {
    if (closed) return;
    const data = encodeRoomFrame(frame);
    channel.post(data);
    queueMicrotask(() => receive(data));
  };

  // The client side, in every tab.
  const client = createCanonicalRoomClient({
    snapshot,
    self: tab,
    post: send,
    presenceRefreshMs,
    onInvalid: (message, cause) => report("invalidMessage", message, cause),
  });

  // The authority side, in the tab holding the lock.
  let leader: CanonicalRoomLeader | undefined;
  let release = (): void => {};
  let pendingAppend: Promise<unknown> = Promise.resolve();

  const stepDown = (): void => {
    leader?.stop();
    leader = undefined;
    const finish = release;
    release = (): void => {};
    void pendingAppend.then(
      () => {
        finish();
        return undefined;
      },
      () => {
        finish();
        return undefined;
      },
    );
  };

  const lead = async (): Promise<void> => {
    if (closed) return;
    const led = await leadCanonicalRoom({
      document,
      store: journalStore(journal, (write) => {
        pendingAppend = write.catch(() => undefined);
      }),
      ...(idBlockSizes === undefined ? {} : { idBlockSizes }),
      send,
      // A leader that cannot store steps down without answering.
      onStop: (error) => {
        reportHost(error);
        const stepped = leader?.term;
        stepDown();
        // This tab no longer follows the term it led: its unanswered calls
        // are lost, and it stands again, so a later leader (this tab or
        // another) rebuilds from the journal and announces a higher term.
        if (client.term === stepped) client.unfollow({ forgetTerm: false });
        if (!closed) void contend();
      },
      onError: reportHost,
    });
    if (led.isErr()) {
      reportHost(led.error);
      return;
    }
    if (closed) {
      led.value.stop();
      return;
    }
    const released = new Promise<void>((resolve) => {
      release = resolve;
    });
    leader = led.value;
    send({ type: "leader", term: leader.term, headRev: leader.headRev });
    await released;
  };

  const receive = (data: unknown): void => {
    if (closed) return;
    if (typeof data !== "string") return;
    const frame = decodeRoomFrame(data);
    if (frame === undefined) {
      report("invalidMessage", "A message on the room's channel is malformed.");
      return;
    }
    leader?.receive(frame);
    client.receive(frame);
  };

  const offMessage = channel.onMessage(receive);

  send({ type: "discover", from: tab });
  send({ type: "presenceQuery", from: tab });
  const contend = async (): Promise<void> => {
    const held = await Result.tryPromise({
      try: () => environment.requestLock(name, abort.signal, lead),
      catch: (error: unknown) => error,
    });
    // Giving up the request on close rejects it: that is no error.
    if (held.isErr() && !abort.signal.aborted)
      report(
        "lockUnavailable",
        "The room's lock could not be requested.",
        held.error,
      );
  };
  void contend();

  const { transport } = client;
  return {
    snapshot,
    get headRev() {
      return transport.headRev;
    },
    get connected() {
      return transport.connected;
    },
    get leading() {
      return leader !== undefined;
    },
    submit: transport.submit,
    subscribe: transport.subscribe,
    onConnection: transport.onConnection,
    grantIdLease: transport.grantIdLease,
    renewIdLease: transport.renewIdLease,
    presence: transport.presence,
    close: () => {
      if (closed) return;
      try {
        client.withdrawPresence();
      } finally {
        closed = true;
        abort.abort();
        stepDown();
        offMessage();
        channel.close();
        client.close();
      }
    },
  };
};
