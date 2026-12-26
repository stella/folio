import {
  type IdLeaseKind,
  type SequencedBatch,
  validateDocumentBatch,
  validateSequencedBatch,
} from "@stll/docx-core/ops";

import { runEveryStep } from "../utils/runEveryStep";
import {
  type CanonicalPresenceChannel,
  type CanonicalPresenceState,
  parseCanonicalPresence,
} from "./canonicalPresence";
import type {
  CanonicalRoomSubmission,
  CanonicalRoomTransport,
} from "./canonicalRoomTransport";
import {
  type CanonicalRoomFrame,
  decodeLeaseGrant,
  decodeLeaseRenewal,
  decodeRoomSubmission,
  UNAVAILABLE_LEASE_ANSWER,
} from "./canonicalRoomWire";

/*
 * The client side of a room reached over frames (canonicalRoomWire.ts),
 * which the tab room and the socket transport share. It follows the
 * authority a `leader` frame announces, sends its requests under that
 * authority's term, and counts every call the authority left unanswered as
 * lost once it follows another one, or none. A lease call waits for an
 * authority and is sent again to each new one. Resubmitting a lost batch is
 * the controller's (canonicalCollaboration.ts), never the client's.
 */

/** A lease call waiting for the authority, sent again to each new one. */
type LeaseRequest = {
  frame: (term: number) => CanonicalRoomFrame;
  /** Settle with the authority's answer; false when it is malformed. */
  settle: (answer: unknown) => boolean;
};

const PRESENCE_TIMEOUTS = 3;

/** @internal */
export type CanonicalRoomClientOptions = {
  snapshot: string;
  /** This client's name in the frames it sends. */
  self: string;
  /** Send a frame toward the room's authority and its peers. */
  post(frame: CanonicalRoomFrame): void;
  /** Whether a frame addressed to `to` is for this client; by default, `to` is its name. */
  addressed?: (to: string) => boolean;
  /**
   * How often the client publishes its presence again, and a third of how
   * long a silent peer's presence is kept. 0 publishes only on change and
   * keeps presence until the peer withdraws it.
   */
  presenceRefreshMs: number;
  /** A frame's payload is malformed and was ignored. */
  onInvalid(message: string, cause?: unknown): void;
};

/** @internal */
export type CanonicalRoomClient = {
  readonly transport: CanonicalRoomTransport & {
    readonly presence: CanonicalPresenceChannel;
  };
  /** The term followed, or last followed. */
  readonly term: number;
  receive(frame: CanonicalRoomFrame): void;
  /**
   * Follow no authority: unanswered calls are lost. `forgetTerm` follows the
   * next one announced at any term (a new connection), not only a later one.
   */
  unfollow(options: { forgetTerm: boolean }): void;
  /** Publish this client's presence again and ask every peer for theirs. */
  queryPresence(): void;
  /** Withdraw this client's presence while the transport can still post. */
  withdrawPresence(): void;
  /** Leave: withdraw presence, lose every call, settle every lease call. */
  close(): void;
};

/** @internal */
export const createCanonicalRoomClient = ({
  snapshot,
  self,
  post,
  addressed = (to) => to === self,
  presenceRefreshMs,
  onInvalid,
}: CanonicalRoomClientOptions): CanonicalRoomClient => {
  let closed = false;
  let term = 0;
  let headRev = 0;
  const answers = new Map<string, (outcome: CanonicalRoomSubmission) => void>();
  const subscriptions = new Set<(batch: SequencedBatch) => void>();
  const connectionListeners = new Set<(connected: boolean) => void>();
  const leaseRequests = new Map<string, LeaseRequest>();
  // Whether an authority of `term` is known to be serving.
  let following = false;
  let transition = 0;
  const connected = () => !closed && following;

  const notifyConnection = (next: boolean): void => {
    const current = transition;
    runEveryStep(
      [...connectionListeners].map((listener) => () => {
        if (current === transition) listener(next);
      }),
    );
  };
  const loseConnection = (): void => {
    following = false;
    transition++;
    const lost = [...answers];
    answers.clear();
    subscriptions.clear();
    for (const [opId, resolve] of lost) resolve({ type: "disconnected", opId });
    notifyConnection(false);
  };

  const followLeader = (next: number, announcedHead: number): void => {
    if (next <= term) return;
    let expected = transition;
    const superseded = () => closed || transition !== expected;
    runEveryStep([
      () => {
        if (!following) return;
        expected += 1;
        loseConnection();
      },
      () => {
        if (superseded()) return;
        term = next;
        following = true;
        headRev = Math.max(headRev, announcedHead);
        transition += 1;
        expected = transition;
        const waiting = [...leaseRequests];
        runEveryStep([
          () => notifyConnection(true),
          () => {
            for (const [id, request] of waiting) {
              if (superseded()) return;
              if (leaseRequests.has(id)) post(request.frame(next));
            }
          },
        ]);
      },
    ]);
  };

  /** Batches a subscriber's change of leader outdates come again from the new one. */
  const deliver = (batches: readonly unknown[]): void => {
    const current = transition;
    runEveryStep(
      batches.map((value) => () => {
        if (transition !== current) return;
        const batch = validateSequencedBatch(value);
        if (batch.isErr()) {
          onInvalid(batch.error.message, batch.error);
          return;
        }
        headRev = Math.max(headRev, batch.value.revision);
        runEveryStep(
          [...subscriptions].map((listener) => () => {
            if (subscriptions.has(listener)) listener(batch.value);
          }),
        );
      }),
    );
  };

  const settleAnswer = (value: unknown): void => {
    const outcome = decodeRoomSubmission(value);
    if (outcome === undefined) {
      onInvalid("A submission's answer is malformed.");
      return;
    }
    if (outcome.type === "ack") headRev = Math.max(headRev, outcome.rev);
    const resolve = answers.get(outcome.opId);
    if (resolve === undefined) return;
    answers.delete(outcome.opId);
    resolve(outcome);
  };

  const requestLease = <T>(
    actor: string,
    kind: IdLeaseKind | undefined,
    decode: (answer: unknown) => T | undefined,
  ): Promise<T> =>
    new Promise((resolve) => {
      const request = crypto.randomUUID();
      const pending: LeaseRequest = {
        frame: (current) => ({
          type: "lease",
          term: current,
          from: self,
          request,
          actor,
          ...(kind === undefined ? {} : { kind }),
        }),
        settle: (answer) => {
          const decoded = decode(answer);
          if (decoded === undefined) return false;
          leaseRequests.delete(request);
          resolve(decoded);
          return true;
        },
      };
      if (closed) {
        pending.settle(UNAVAILABLE_LEASE_ANSWER);
        return;
      }
      leaseRequests.set(request, pending);
      if (connected()) post(pending.frame(term));
    });

  // Presence, beside the room.
  const presenceStates = new Map<string, { state: unknown; heard: number }>();
  const presenceListeners = new Set<(peer: string, state: unknown) => void>();
  let ownPresence: CanonicalPresenceState | null = null;
  const notifyPresence = (peer: string, state: unknown): void => {
    runEveryStep(
      [...presenceListeners].map((listener) => () => listener(peer, state)),
    );
  };
  /**
   * Whether a state arriving from a peer is older than the one held from
   * it: the same sender and instance, at a clock no later. Deliveries
   * reorder, and the held state is what a listener subscribing later is
   * handed, so it must be the sender's latest, as a viewer keeps it.
   */
  const olderThanHeld = (held: unknown, arriving: unknown): boolean => {
    const before = parseCanonicalPresence(held);
    const after = parseCanonicalPresence(arriving);
    return (
      before !== undefined &&
      after !== undefined &&
      before.actor === after.actor &&
      before.instance === after.instance &&
      after.clock <= before.clock
    );
  };
  const postPresence = (): void => {
    if (ownPresence !== null)
      post({ type: "presence", from: self, state: ownPresence });
  };

  const receive = (frame: CanonicalRoomFrame): void => {
    if (closed) return;
    switch (frame.type) {
      case "leader":
        followLeader(frame.term, frame.headRev);
        return;
      case "sequenced":
        if (!following || frame.term !== term) return;
        if (frame.to !== undefined && !addressed(frame.to)) return;
        deliver(frame.batches);
        return;
      case "answer":
        if (following && frame.term === term && addressed(frame.to))
          settleAnswer(frame.outcome);
        return;
      case "leaseAnswer": {
        if (!following || frame.term !== term || !addressed(frame.to)) return;
        const request = leaseRequests.get(frame.request);
        if (request !== undefined && !request.settle(frame.answer))
          onInvalid("A lease answer is malformed.");
        return;
      }
      case "presence": {
        if (frame.from === self) return;
        const held = presenceStates.get(frame.from);
        if (frame.state === null) presenceStates.delete(frame.from);
        else if (held !== undefined && olderThanHeld(held.state, frame.state)) {
          // The peer is alive; what it said last still stands.
          held.heard = Date.now();
          return;
        } else
          presenceStates.set(frame.from, {
            state: frame.state,
            heard: Date.now(),
          });
        notifyPresence(frame.from, frame.state);
        return;
      }
      case "presenceQuery":
        if (frame.from !== self) postPresence();
        return;
      case "discover":
      case "submit":
      case "catchUp":
      case "lease":
        return;
      default: {
        const exhaustive: never = frame;
        return exhaustive;
      }
    }
  };

  const refresh =
    presenceRefreshMs > 0
      ? setInterval(() => {
          postPresence();
          const silentSince =
            Date.now() - presenceRefreshMs * PRESENCE_TIMEOUTS;
          for (const [peer, { heard }] of presenceStates)
            if (heard < silentSince) {
              presenceStates.delete(peer);
              notifyPresence(peer, null);
            }
        }, presenceRefreshMs)
      : undefined;

  const transport: CanonicalRoomClient["transport"] = {
    snapshot,
    get headRev() {
      return headRev;
    },
    get connected() {
      return connected();
    },
    submit: (batch) => {
      if (!connected())
        return Promise.resolve({ type: "disconnected", opId: batch.opId });
      // What the authority would answer first, without the trip.
      const valid = validateDocumentBatch(batch);
      if (valid.isErr())
        return Promise.resolve({
          type: "reject",
          opId: batch.opId,
          reason: valid.error,
          headRev,
        });
      return new Promise((resolve) => {
        answers.get(batch.opId)?.({ type: "disconnected", opId: batch.opId });
        answers.set(batch.opId, resolve);
        post({ type: "submit", term, from: self, batch: valid.value });
      });
    },
    subscribe: (afterRev, onSequenced) => {
      if (!connected()) return () => {};
      const subscription = (batch: SequencedBatch) => onSequenced(batch);
      subscriptions.add(subscription);
      post({ type: "catchUp", term, from: self, afterRev });
      return () => {
        subscriptions.delete(subscription);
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
    presence: {
      publish: (state) => {
        ownPresence = state;
        post({ type: "presence", from: self, state });
      },
      subscribe: (listener) => {
        presenceListeners.add(listener);
        queueMicrotask(() => {
          if (!presenceListeners.has(listener)) return;
          for (const [peer, { state }] of presenceStates) listener(peer, state);
        });
        return () => {
          presenceListeners.delete(listener);
        };
      },
    },
  };

  return {
    transport,
    get term() {
      return term;
    },
    receive,
    unfollow: ({ forgetTerm }) => {
      const departed = forgetTerm ? [...presenceStates.keys()] : [];
      transition++;
      if (forgetTerm) {
        term = 0;
        presenceStates.clear();
      }
      runEveryStep([
        () => {
          if (following) loseConnection();
        },
        ...departed.map((peer) => () => {
          if (!presenceStates.has(peer)) notifyPresence(peer, null);
        }),
      ]);
    },
    queryPresence: () => {
      postPresence();
      post({ type: "presenceQuery", from: self });
    },
    withdrawPresence: () => {
      if (ownPresence === null) return;
      ownPresence = null;
      post({ type: "presence", from: self, state: null });
    },
    close: () => {
      if (closed) return;
      const wasConnected = connected();
      closed = true;
      transition++;
      if (refresh !== undefined) clearInterval(refresh);
      const waiting = [...leaseRequests.values()];
      leaseRequests.clear();
      for (const request of waiting) request.settle(UNAVAILABLE_LEASE_ANSWER);
      if (wasConnected) loseConnection();
    },
  };
};
