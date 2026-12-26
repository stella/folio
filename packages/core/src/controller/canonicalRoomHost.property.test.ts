import { Result } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  DOCUMENT_OP_SCHEMA_VERSION,
  type DocumentBatch,
  MAX_BATCH_WIRE_BYTES,
  validateDocumentBatch,
} from "@stll/docx-core/ops";

import type { ArbitraryValue } from "../../../../test/arbitraryValue";
import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyConfig,
  propertyTestTimeout,
  runDetails,
} from "../../../../test/property-testing";
import {
  LOCAL_KINDS,
  type LocalKind,
  MAX_PEERS,
  paragraphs,
} from "./__tests__/canonicalPeerEdits";
import {
  createRoomPeers,
  emptyRoomCoverage,
  ROOM_BLOCK_SIZES,
  type RoomCoverage,
  type RoomPeer,
  settle,
} from "./__tests__/canonicalRoomPeers";
import { parseCanonicalPresence } from "./canonicalPresence";
import { restoreCanonicalRoomAuthority } from "./canonicalRoomAuthority";
import { createCanonicalRoomClient } from "./canonicalRoomClient";
import {
  type CanonicalBatchAuthors,
  type CanonicalRoomAdmission,
  type CanonicalRoomAttachment,
  type CanonicalRoomRequest,
  type CanonicalRoomServer,
  type CanonicalRoomStore,
  listBatchAuthors,
  serveCanonicalRoom,
} from "./canonicalRoomHost";
import {
  type CanonicalRoomFrame,
  decodeRoomFrame,
  decodeRoomSubmission,
  encodeRoomFrame,
  toWireJson,
} from "./canonicalRoomWire";
import {
  type CanonicalMessageSocket,
  createCanonicalSocketTransport,
} from "./canonicalSocketTransport";

setDefaultTimeout(propertyTestTimeout(180_000));

/*
 * 3 or 4 peers reach a room over message sockets, each a real canonical
 * session joined through the controller to a socket transport. Every
 * message waits in its connection's queue, one per direction, delivered in
 * order as a WebSocket delivers it; which connection delivers next is
 * random. A peer's connection may drop (its messages in flight are lost)
 * and come back to the room's newest host. A second host may take the room
 * over at a higher term while the first still serves its connections: the
 * first host's next append is refused as stale, and it steps down and
 * closes them. One peer may be read-only: the hosts refuse its
 * submissions. Every host refuses a request naming an actor that is not
 * its peer's.
 *
 * Checked once the network is drained and every stale host has stepped
 * down: the peers hold the document a fresh restore from the store holds,
 * at its head revision; every acknowledged batch is in the stored records
 * at its revision; no two hosts appended under one term; and no refused
 * submission reached the store.
 */

type Command =
  | { type: "local"; peer: number; kind: LocalKind; seed: number }
  | { type: "deliver"; seed: number }
  | { type: "drop"; peer: number }
  | { type: "reconnect"; seed: number }
  | { type: "persist" }
  | { type: "failover" };

const commandArbitrary: fc.Arbitrary<Command> = fc.oneof(
  {
    weight: 6,
    arbitrary: fc.record({
      type: fc.constant("local" as const),
      peer: fc.nat({ max: MAX_PEERS - 1 }),
      kind: fc.constantFrom(...LOCAL_KINDS),
      seed: fc.nat(),
    }),
  },
  {
    weight: 10,
    arbitrary: fc.record({
      type: fc.constant("deliver" as const),
      seed: fc.nat(),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("drop" as const),
      peer: fc.nat({ max: MAX_PEERS - 1 }),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      type: fc.constant("reconnect" as const),
      seed: fc.nat(),
    }),
  },
  { weight: 4, arbitrary: fc.constant({ type: "persist" as const }) },
  { weight: 1, arbitrary: fc.constant({ type: "failover" as const }) },
);

type HostCoverage = RoomCoverage & {
  failovers: number;
  staleStepDowns: number;
  drops: number;
  refused: number;
  /** Leader frames sent while a batch waited to be stored. */
  announcedWaiting: number;
};

/** What a run leaves behind, for the laws. */
export type RoomObservation = {
  /** Every append the store took, in order: which host, under which term. */
  appends: readonly { host: number; term: number; activeTerm: number }[];
  /** The stored records, as the store holds them. */
  records: readonly unknown[];
  /** Every acknowledgement sent, with the operation stored at its revision. */
  acked: readonly { opId: string; rev: number; stored: string | undefined }[];
  /** Every operation id a host refused to sequence. */
  refused: ReadonlySet<string>;
  /** Every head a host announced, with the batches stored when it did. */
  announced: readonly { headRev: number; stored: number }[];
};

/** The operation ids of the stored batches, in order. */
const journalOf = (records: readonly unknown[]): string[] =>
  records.flatMap((record) => {
    const batch: unknown =
      typeof record === "object" && record !== null && "batch" in record
        ? record.batch
        : undefined;
    return typeof batch === "object" &&
      batch !== null &&
      "opId" in batch &&
      typeof batch.opId === "string"
      ? [batch.opId]
      : [];
  });

/**
 * The laws over what a run observed, each broken one as a line: one writer
 * per term, every acknowledged batch stored at its revision, no refused
 * batch stored, and no head announced before its batches were stored.
 */
const roomLawViolations = ({
  appends,
  records,
  acked,
  refused,
  announced,
}: RoomObservation): string[] => {
  const violations: string[] = [];
  const writers = new Map<number, number>();
  for (const { host, term, activeTerm } of appends) {
    if (term !== activeTerm)
      violations.push(
        `Stale append under term ${term} while serving ${activeTerm}.`,
      );
    const writer = writers.get(term);
    if (writer !== undefined && writer !== host)
      violations.push(`Hosts ${writer} and ${host} both appended at ${term}.`);
    writers.set(term, host);
  }
  const journal = journalOf(records);
  for (const { opId, rev, stored } of acked) {
    if (stored !== opId)
      violations.push(`Acknowledged ${opId} before it was stored at ${rev}.`);
    if (journal.at(rev - 1) !== opId)
      violations.push(`Acknowledged ${opId} is not stored at ${rev}.`);
  }
  for (const opId of journal)
    if (refused.has(opId)) violations.push(`Refused ${opId} was stored.`);
  for (const { headRev, stored } of announced)
    if (headRev > stored)
      violations.push(`Head ${headRev} was announced with ${stored} stored.`);
  return violations;
};

/** The defect a calibration plants in a run's store. */
type StoreFault = "unfenced";

/**
 * The room's store: records fenced by term and count. An append waits until
 * `persist` stores it (oldest first), and is fenced then, as a write that
 * lands later would be. `unfenced` takes every append, as a store that
 * checks neither would.
 */
const createStore = (fault: StoreFault | undefined) => {
  let term = 0;
  const records: unknown[] = [];
  const appends: RoomObservation["appends"][number][] = [];
  const waiting: { batch: boolean; persist(): void }[] = [];
  const forHost = (host: number): CanonicalRoomStore => ({
    takeOver: async () => {
      term += 1;
      return { term, records: [...records] };
    },
    append: (append) =>
      new Promise((resolve) => {
        const persist = () => {
          if (fault === undefined && append.term < term)
            resolve(Result.err({ reason: "staleTerm" }));
          else if (fault === undefined && append.fromSeq !== records.length)
            resolve(Result.err({ reason: "seqConflict" }));
          else {
            appends.push({ host, term: append.term, activeTerm: term });
            records.push(...append.records.map((record) => toWireJson(record)));
            resolve(Result.ok(undefined));
          }
        };
        waiting.push({
          batch: append.records.some((record) => record.type === "sequenced"),
          persist,
        });
      }),
  });
  /** Store the oldest waiting append; false when none waits. */
  const persist = (): boolean => {
    const next = waiting.shift();
    next?.persist();
    return next !== undefined;
  };
  return {
    forHost,
    records,
    appends,
    persist,
    get waiting() {
      return waiting.length;
    },
    get batchWaiting() {
      return waiting.some(({ batch }) => batch);
    },
  };
};

type Peer = { index: number };
const actorOf = ({ index }: Peer) => `actor-${index}`;

/**
 * A host's vouching: every request names its own peer's actor, and the
 * read-only peer submits nothing.
 */
const vouch =
  (readOnly: number | undefined, refused: Set<string>) =>
  (peer: Peer, request: CanonicalRoomRequest): CanonicalRoomAdmission => {
    switch (request.type) {
      case "submit": {
        const { batch } = request;
        if (batch.actor !== actorOf(peer) || peer.index === readOnly) {
          refused.add(batch.opId);
          return { type: "refuse", message: "The peer may not edit." };
        }
        return { type: "admit" };
      }
      case "lease":
        return request.actor === actorOf(peer)
          ? { type: "admit" }
          : { type: "refuse", message: "Another actor's lease." };
      case "presence":
        return parseCanonicalPresence(request.state)?.actor === actorOf(peer)
          ? { type: "admit" }
          : { type: "refuse", message: "Another actor's presence." };
      default: {
        const exhaustive: never = request;
        return exhaustive;
      }
    }
  };

type Connection = {
  peer: number;
  host: number;
  toServer: string[];
  toClient: string[];
  open: boolean;
  attachment: CanonicalRoomAttachment;
};

/** A peer's socket, which outlives each connection it makes. */
type ClientSocket = CanonicalMessageSocket & {
  connection: Connection | undefined;
  hear(text: string): void;
  opened(): void;
  closed(): void;
};

const createClientSocket = (): ClientSocket => {
  const listeners = {
    message: new Set<(text: string) => void>(),
    open: new Set<() => void>(),
    close: new Set<() => void>(),
  };
  const subscribe =
    <T>(set: Set<T>) =>
    (listener: T) => {
      set.add(listener);
      return () => {
        set.delete(listener);
      };
    };
  const socket: ClientSocket = {
    connection: undefined,
    get open() {
      return socket.connection?.open === true;
    },
    send: (text) => {
      if (socket.connection?.open === true)
        socket.connection.toServer.push(text);
    },
    onMessage: subscribe(listeners.message),
    onOpen: subscribe(listeners.open),
    onClose: subscribe(listeners.close),
    hear: (text) => {
      for (const listener of [...listeners.message]) listener(text);
    },
    opened: () => {
      for (const listener of [...listeners.open]) listener();
    },
    closed: () => {
      for (const listener of [...listeners.close]) listener();
    },
  };
  return socket;
};

const MAX_HOSTS = 3;

const simulate = async ({
  peersCount,
  readOnly,
  commands,
  fault,
  coverage,
}: {
  peersCount: number;
  readOnly: number | undefined;
  commands: readonly Command[];
  fault: StoreFault | undefined;
  coverage: HostCoverage;
}): Promise<void> => {
  const room = await createRoomPeers(coverage, peersCount);
  const store = createStore(fault);
  const refused = new Set<string>();
  const acked: RoomObservation["acked"][number][] = [];
  const announced: { headRev: number; stored: number }[] = [];
  const hosts: CanonicalRoomServer<Peer>[] = [];
  const connections = new Set<Connection>();
  const submitted = new Map<string, Connection>();
  const sockets: ClientSocket[] = [];
  const peers: (RoomPeer | undefined)[] = [];
  const joining = new Set<Promise<void>>();

  const startHost = async (): Promise<void> => {
    const host = hosts.length;
    const served = await serveCanonicalRoom<Peer>({
      document: room.base,
      store: store.forHost(host),
      idBlockSizes: ROOM_BLOCK_SIZES,
      admit: vouch(readOnly, refused),
      onStop: (error) => {
        if (error.reason === "staleTerm") coverage.staleStepDowns += 1;
      },
    });
    hosts.push(served.unwrap());
  };
  const newest = () => hosts.at(-1);

  const close = (connection: Connection): void => {
    if (!connection.open) return;
    connection.open = false;
    connections.delete(connection);
    connection.attachment.detach();
    const socket = sockets[connection.peer];
    if (socket?.connection !== connection) return;
    // A socket hears of its close after the call that closed it.
    queueMicrotask(() => socket.closed());
  };

  const connect = (index: number): void => {
    const socket = sockets[index];
    const host = newest();
    if (socket === undefined || host === undefined || socket.open) return;
    const connection: Connection = {
      peer: index,
      host: hosts.length - 1,
      toServer: [],
      toClient: [],
      open: true,
      attachment: { receive: () => {}, detach: () => {} },
    };
    socket.connection = connection;
    connections.add(connection);
    connection.attachment = host.attach(
      { index },
      {
        send: (text) => {
          const frame = decodeRoomFrame(text);
          if (frame?.type === "leader") {
            announced.push({
              headRev: frame.headRev,
              stored: journalOf(store.records).length,
            });
            if (store.batchWaiting) coverage.announcedWaiting += 1;
          }
          if (frame?.type === "answer") {
            const outcome = decodeRoomSubmission(frame.outcome);
            if (outcome?.type === "ack") {
              const { opId, rev } = outcome;
              acked.push({
                opId,
                rev,
                stored: journalOf(store.records).at(rev - 1),
              });
            }
          }
          if (connection.open) connection.toClient.push(text);
        },
        close: () => close(connection),
      },
    );
    if (connection.open) socket.opened();
  };

  /** Deliver the next message of one connection with one waiting. */
  const deliver = (seed: number): boolean => {
    const queues: {
      connection: Connection;
      direction: "toServer" | "toClient";
    }[] = [];
    for (const connection of connections)
      for (const direction of ["toServer", "toClient"] as const)
        if (connection[direction].length > 0)
          queues.push({ connection, direction });
    const picked = queues.at(seed % Math.max(queues.length, 1));
    if (picked === undefined) return false;
    const { connection, direction } = picked;
    const text = connection[direction].shift();
    if (text === undefined) return false;
    if (direction === "toServer") {
      const frame = decodeRoomFrame(text);
      if (frame?.type === "submit") {
        const batch = validateDocumentBatch(frame.batch);
        if (batch.isOk()) {
          const { opId } = batch.value;
          const previous = submitted.get(opId);
          if (previous?.peer === connection.peer && previous !== connection)
            coverage.resubmitted += 1;
          submitted.set(opId, connection);
        }
      }
      connection.attachment.receive(text);
    } else sockets[connection.peer]?.hear(text);
    return true;
  };

  /** Deliver a message, or store an append when none is waiting. */
  const step = (): boolean => deliver(0) || store.persist();
  const drain = async (): Promise<void> => {
    await settle();
    for (let steps = 0; ; steps += 1) {
      expect(steps).toBeLessThan(40_000);
      if (!step() && joining.size === 0) {
        await settle();
        if (!step() && joining.size === 0) return;
      }
      await settle();
    }
  };

  await startHost();
  for (let index = 0; index < peersCount; index += 1) {
    const socket = createClientSocket();
    sockets[index] = socket;
    const transport = createCanonicalSocketTransport({
      socket,
      snapshot: room.snapshot,
      onError: (message) => {
        throw new Error(message);
      },
    });
    connect(index);
    const joined = (async () => {
      peers[index] = await room.join({
        index,
        incarnation: 0,
        transport,
      });
    })().finally(() => joining.delete(joined));
    joining.add(joined);
  }
  await settle();

  for (const command of commands) {
    switch (command.type) {
      case "local": {
        const peer = peers.at(command.peer % peersCount);
        if (peer === undefined) break;
        room.edit(
          peer,
          peers.flatMap((other) => (other === undefined ? [] : [other])),
          command.kind,
          command.seed,
        );
        break;
      }
      case "deliver":
        deliver(command.seed);
        break;
      case "drop": {
        const connection = sockets[command.peer % peersCount]?.connection;
        if (connection === undefined || !connection.open) break;
        coverage.drops += 1;
        close(connection);
        break;
      }
      case "reconnect": {
        const closed = sockets.flatMap((socket, index) =>
          socket.open ? [] : [index],
        );
        const index = closed.at(command.seed % Math.max(closed.length, 1));
        if (index !== undefined) connect(index);
        break;
      }
      case "persist":
        store.persist();
        break;
      case "failover":
        if (hosts.length >= MAX_HOSTS) break;
        coverage.failovers += 1;
        await startHost();
        break;
      default: {
        const exhaustive: never = command;
        return exhaustive;
      }
    }
    await settle();
  }

  // The room's newest host serves everyone: a stale host that never
  // appended again is stopped, as the change of hands it missed would.
  for (const host of hosts.slice(0, -1)) host.stop();
  await settle();
  for (let index = 0; index < peersCount; index += 1) connect(index);
  await drain();

  const observation: RoomObservation = {
    appends: store.appends,
    records: store.records,
    acked,
    refused,
    announced,
  };
  expect(roomLawViolations(observation)).toEqual([]);
  coverage.refused += refused.size;
  const authority = restoreCanonicalRoomAuthority({
    document: room.base,
    records: store.records,
    idBlockSizes: ROOM_BLOCK_SIZES,
  }).unwrap();
  expect(newest()?.headRev).toBe(authority.headRev);
  const live = peers.flatMap((peer) => (peer === undefined ? [] : [peer]));
  expect(live).toHaveLength(peersCount);
  for (const peer of live)
    if (peer.index === readOnly)
      expect(
        authority.journal.filter(({ actor }) => actor === peer.actor),
      ).toEqual([]);
  await room.expectConverged({
    peers: live,
    peersCount,
    document: authority.document,
    journal: authority.journal,
    contiguous: () => true,
  });
  for (const host of hosts) host.stop();
};

const law = (fault: StoreFault | undefined, coverage: HostCoverage) =>
  fc.property(
    fc.integer({ min: 3, max: MAX_PEERS }),
    fc.option(fc.nat({ max: MAX_PEERS - 1 }), { nil: undefined }),
    fc.array(commandArbitrary, { minLength: 10, maxLength: 40 }),
    async (peersCount, readOnly, commands) =>
      simulate({ peersCount, readOnly, commands, fault, coverage }),
  );

const deliveries = (count: number, seed = 0): Command[] =>
  Array.from({ length: count }, () => ({ type: "deliver" as const, seed }));
/** Enough deliveries, every third step storing an append, for every peer to join. */
const JOINED: readonly Command[] = Array.from({ length: 90 }, (_, index) =>
  index % 3 === 2
    ? { type: "persist" as const }
    : { type: "deliver" as const, seed: 0 },
);

/**
 * A second host takes over while peer 1's edit waits for the first: the
 * first host's append is refused as stale, it steps down and closes its
 * connections, and peer 1 submits again to the second host.
 */
const STALE_HOST: readonly Command[] = [
  ...JOINED,
  { type: "failover" },
  { type: "local", peer: 1, kind: "type", seed: 0 },
  ...deliveries(4),
  { type: "reconnect", seed: 0 },
  { type: "reconnect", seed: 0 },
  { type: "reconnect", seed: 0 },
  ...JOINED,
  { type: "local", peer: 2, kind: "type", seed: 0 },
];

/** Peer 0's connection drops with its edit in flight, then comes back. */
const DROPPED_IN_FLIGHT: readonly Command[] = [
  ...JOINED,
  { type: "local", peer: 0, kind: "type", seed: 0 },
  ...deliveries(1),
  { type: "drop", peer: 0 },
  { type: "local", peer: 1, kind: "prefix", seed: 1 },
  ...deliveries(6),
  { type: "reconnect", seed: 0 },
];

/** The read-only peer types while another peer edits. */
const READ_ONLY_TYPES: readonly Command[] = [
  ...JOINED,
  { type: "local", peer: 0, kind: "type", seed: 0 },
  { type: "local", peer: 1, kind: "type", seed: 0 },
];

/** A case of the law: how many peers, the read-only one, the commands. */
type LawCase = [number, number | undefined, Command[]];

const EXAMPLES: LawCase[] = [
  [3, undefined, [...STALE_HOST]],
  [3, undefined, [...DROPPED_IN_FLIGHT]],
  [3, 0, [...READ_ONLY_TYPES]],
];

const emptyCoverage = (): HostCoverage => ({
  ...emptyRoomCoverage(),
  failovers: 0,
  staleStepDowns: 0,
  drops: 0,
  refused: 0,
  announcedWaiting: 0,
});

test("peers of a served room converge on the stored journal across drops and host failovers", async () => {
  await assertProperty(law(undefined, emptyCoverage()), {
    numRuns: 10,
    examples: EXAMPLES,
    id: "canonical room host convergence",
  });
  const coverage = emptyCoverage();
  await checkCoverageSample(law(undefined, coverage), 6, {
    map: ([peersCount, readOnly, commands], index): LawCase => {
      const example = EXAMPLES[index % EXAMPLES.length];
      return example === undefined
        ? [peersCount, readOnly, commands]
        : [example[0], example[1], [...example[2], ...commands]];
    },
  });
  expect(coverage.remoteApplied).toBeGreaterThan(0);
  expect(coverage.failovers).toBeGreaterThan(0);
  expect(coverage.staleStepDowns).toBeGreaterThan(0);
  expect(coverage.drops).toBeGreaterThan(0);
  expect(coverage.resubmitted).toBeGreaterThan(0);
  expect(coverage.refused).toBeGreaterThan(0);
  expect(coverage.announcedWaiting).toBeGreaterThan(0);
});

test("the property catches a store that fences no append", async () => {
  const example = { peersCount: 3, readOnly: undefined, commands: STALE_HOST };
  const coverage = emptyCoverage();
  await simulate({ ...example, fault: undefined, coverage });
  // The example reaches the append the fault then lets through (#4834,
  // adbb9b7660ca23a6: it once ran before the peers had joined).
  expect(coverage.staleStepDowns).toBeGreaterThan(0);
  await expect(
    simulate({ ...example, fault: "unfenced", coverage: emptyCoverage() }),
  ).rejects.toThrow("Stale append");
});

test("the laws catch a corrupted observation", () => {
  const sequenced = (opId: string) => ({
    type: "sequenced",
    batch: { opId },
  });
  const sound: RoomObservation = {
    appends: [
      { host: 0, term: 1, activeTerm: 1 },
      { host: 1, term: 2, activeTerm: 2 },
    ],
    records: [sequenced("a"), sequenced("b")],
    acked: [
      { opId: "a", rev: 1, stored: "a" },
      { opId: "b", rev: 2, stored: "b" },
    ],
    refused: new Set(["c"]),
    announced: [
      { headRev: 0, stored: 0 },
      { headRev: 2, stored: 2 },
    ],
  };
  expect(roomLawViolations(sound)).toEqual([]);
  const corrupted: RoomObservation[] = [
    {
      ...sound,
      appends: [...sound.appends, { host: 0, term: 2, activeTerm: 2 }],
    },
    { ...sound, records: [sequenced("a")] },
    { ...sound, records: [sequenced("b"), sequenced("a")] },
    { ...sound, refused: new Set(["b"]) },
    { ...sound, announced: [{ headRev: 2, stored: 1 }] },
  ];
  for (const observation of corrupted)
    expect(roomLawViolations(observation)).not.toEqual([]);
});

test("a transport over a socket that is already open finds the authority", async () => {
  const room = await createRoomPeers(emptyRoomCoverage());
  const host = (
    await serveCanonicalRoom<Peer>({
      document: room.base,
      store: createStore(undefined).forHost(0),
      idBlockSizes: ROOM_BLOCK_SIZES,
    })
  ).unwrap();
  const listeners = new Set<(text: string) => void>();
  // The server announces itself on attach, before the transport listens.
  const attachment = host.attach(
    { index: 0 },
    {
      send: (text) => {
        for (const listener of [...listeners]) listener(text);
      },
      close: () => {},
    },
  );
  const socket: CanonicalMessageSocket = {
    open: true,
    send: (text) => attachment.receive(text),
    onMessage: (listener) => {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    onOpen: () => () => {},
    onClose: () => () => {},
  };
  const transport = createCanonicalSocketTransport({
    socket,
    snapshot: room.snapshot,
  });
  await settle();
  expect(transport.connected).toBe(true);
  expect(transport.headRev).toBe(0);
  transport.close();
  host.stop();
});

test("connection listeners supersede older notifications and send one lease request", async () => {
  const sent: CanonicalRoomFrame[] = [];
  const client = createCanonicalRoomClient({
    snapshot: "room",
    self: "peer",
    post: (frame) => sent.push(frame),
    presenceRefreshMs: 0,
    onInvalid: () => {},
  });
  const { transport } = client;
  const notifications: boolean[] = [];
  const disconnected: boolean[] = [];
  const stop = transport.onConnection((connected) => {
    if (connected) void transport.renewIdLease("actor", "paragraph");
    else {
      disconnected.push(transport.connected);
      client.receive({ type: "leader", term: 3, headRev: 3 });
    }
  });
  transport.onConnection((connected) => notifications.push(connected));
  client.receive({ type: "leader", term: 1, headRev: 1 });
  client.receive({ type: "leader", term: 2, headRev: 2 });
  expect(client.term).toBe(3);
  expect(notifications).toEqual([true, true]);
  expect(disconnected).toEqual([false]);
  expect(sent.map((frame) => frame.type === "lease" && frame.term)).toEqual([
    1, 3, 3,
  ]);
  stop();
  client.close();
  await Promise.resolve();
});

test("a stored lease renewal returns the same block after takeover", async () => {
  const { base } = await createRoomPeers(emptyRoomCoverage());
  const initial = restoreCanonicalRoomAuthority({
    document: base,
    records: [],
  }).unwrap();
  const renewal = {
    actor: "actor",
    kind: "paragraph",
    request: "renewal",
  } as const;
  expect(initial.renewIdLease(renewal).answer.isErr()).toBe(true);
  const granted = initial.grantIdLease(renewal.actor);
  const renewed = initial.renewIdLease(renewal);
  const restored = restoreCanonicalRoomAuthority({
    document: base,
    records: [...granted.records, ...renewed.records],
  }).unwrap();
  const retry = restored.renewIdLease(renewal);
  expect(retry.answer.unwrap()).toEqual(renewed.answer.unwrap());
  expect(retry.records).toEqual([]);
});

test("an oversized sequenced batch cannot advance the authority", async () => {
  const { base } = await createRoomPeers(emptyRoomCoverage());
  const authority = restoreCanonicalRoomAuthority({
    document: base,
    records: [],
  }).unwrap();
  const at = { ...HOME, blockId: paragraphs(base).at(0)?.paraId ?? "" };
  const batch = decodedBatch([
    { type: "insertText", at, text: "", runProps: "inherit" },
  ]);
  const payloadBytes = MAX_BATCH_WIRE_BYTES - JSON.stringify(batch).length;
  expect(payloadBytes).toBeGreaterThan(0);
  const large = {
    ...batch,
    ops: [
      {
        type: "insertText",
        at,
        text: "a".repeat(payloadBytes),
        runProps: "inherit",
      },
    ],
  } as const satisfies DocumentBatch;
  expect(validateDocumentBatch(large).isOk()).toBe(true);
  const submitted = authority.submit(large);
  expect(submitted.answer).toMatchObject({
    type: "reject",
    reason: { reason: "invalidBatch" },
  });
  expect(submitted.records).toEqual([]);
  expect(authority.document).toBe(base);
  expect(authority.headRev).toBe(0);
});

test("a host refuses a forged batch and leases for another actor, storing nothing", async () => {
  const room = await createRoomPeers(emptyRoomCoverage());
  const store = createStore(undefined);
  const refused = new Set<string>();
  const host = (
    await serveCanonicalRoom<Peer>({
      document: room.base,
      store: store.forHost(0),
      idBlockSizes: ROOM_BLOCK_SIZES,
      admit: vouch(undefined, refused),
    })
  ).unwrap();
  const heard: unknown[] = [];
  const attachment = host.attach(
    { index: 1 },
    {
      send: (text) => heard.push(JSON.parse(text)),
      close: () => {},
    },
  );
  const forged = {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    opId: "forged",
    actor: "actor-0",
    baseRev: 0,
    ops: [],
  };
  attachment.receive(
    encodeRoomFrame({
      type: "lease",
      term: host.term,
      from: "anyone",
      request: "lease-0",
      actor: "actor-0",
    }),
  );
  attachment.receive(
    encodeRoomFrame({
      type: "submit",
      term: host.term,
      from: "anyone",
      batch: forged,
    }),
  );
  for (let round = 0; round < 4; round += 1) await settle();
  expect(store.records).toEqual([]);
  expect(store.waiting).toBe(0);
  expect(refused).toEqual(new Set(["forged"]));
  expect(heard).toMatchObject([
    { type: "leader", term: host.term, headRev: 0 },
    {
      type: "leaseAnswer",
      request: "lease-0",
      answer: { ok: false, refusal: { reason: "notAdmitted" } },
    },
    {
      type: "answer",
      outcome: {
        type: "reject",
        opId: "forged",
        reason: { reason: "notAdmitted" },
      },
    },
  ]);
  host.stop();
});

const W_NAMESPACE =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const HOME = { story: "main", blockId: "00000001", offset: 0 } as const;

/** A batch of `ops`, as the wire decoder reads it. */
const decodedBatch = (ops: readonly unknown[]) =>
  validateDocumentBatch({
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    opId: "op",
    actor: "actor-0",
    baseRev: 0,
    ops,
  }).unwrap();

test("listBatchAuthors lists modelled attribution at any depth", () => {
  const batch = decodedBatch([
    {
      type: "insertText",
      at: HOME,
      text: "x",
      runProps: "inherit",
      revision: { id: 1, author: "Ada", date: "2026-01-01T00:00:00Z" },
    },
    {
      type: "createComment",
      comment: {
        id: 2,
        author: "Grace",
        content: [
          {
            type: "paragraph",
            paraId: "00001000",
            content: [
              { type: "run", content: [{ type: "text", text: "Note" }] },
            ],
          },
        ],
      },
      anchor: { kind: "point", at: HOME },
    },
  ]);
  expect(listBatchAuthors(batch)).toEqual({
    authors: new Set(["Ada", "Grace"]),
    listing: "complete",
  });
});

const escapeAttribute = (value: string): string =>
  value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll('"', "&quot;");

/*
 * An author hidden in markup a batch carries verbatim: a run child kept as
 * XML, an attribute a run kept without a field for it, or a copied part's
 * bytes, in UTF-8 or UTF-16 of either order, signalled by a byte-order mark
 * or a declaration. The element and its prefix vary, it may sit inside
 * other elements, and the markup may be broken. The listing either names
 * the author or says it is opaque; markup that reads must name it.
 */
const PART_ENCODINGS = ["utf-8", "utf-16le", "utf-16be"] as const;
type PartEncoding = (typeof PART_ENCODINGS)[number];

const hiddenArbitrary = fc.record({
  carrier: fc.constantFrom("preservedXml", "keptAttribute", "part"),
  encoding: fc.constantFrom(...PART_ENCODINGS),
  signal: fc.constantFrom("bom", "declaration"),
  author: fc.string({ minLength: 1, maxLength: 12 }),
  prefix: fc.constantFrom("w:", "w15:", "x:", ""),
  element: fc.constantFrom("ins", "del", "moveFrom", "rPrChange", "person"),
  depth: fc.nat({ max: 3 }),
  broken: fc.boolean(),
  text: fc.string({ maxLength: 12 }),
});
type Hidden = ArbitraryValue<typeof hiddenArbitrary>;

const hiddenMarkup = ({
  author,
  prefix,
  element,
  depth,
  broken,
}: Hidden): string => {
  const open = `<${prefix}${element} ${prefix}id="7" ${prefix}author="${escapeAttribute(author)}"`;
  const inner = broken ? open : `${open}/>`;
  return `${"<w:sdt>".repeat(depth)}${inner}${"</w:sdt>".repeat(depth)}`;
};

const BYTE_ORDER_MARKS = {
  "utf-8": [0xef, 0xbb, 0xbf],
  "utf-16le": [0xff, 0xfe],
  "utf-16be": [0xfe, 0xff],
} as const satisfies Record<PartEncoding, readonly number[]>;

/** `text` in `encoding`, as a part's bytes. */
const encodePart = (
  text: string,
  encoding: PartEncoding,
  bom: boolean,
): number[] => {
  const bytes: number[] = bom ? [...BYTE_ORDER_MARKS[encoding]] : [];
  if (encoding === "utf-8") bytes.push(...new TextEncoder().encode(text));
  else
    for (let index = 0; index < text.length; index += 1) {
      const unit = text.charCodeAt(index);
      if (encoding === "utf-16le") bytes.push(unit & 0xff, unit >> 8);
      else bytes.push(unit >> 8, unit & 0xff);
    }
  return bytes;
};

const NO_RESOURCES = {
  styles: { type: "omitted" },
  numbering: { type: "omitted" },
};
const UNCHANGED = { expected: "omitted", next: "omitted", entries: [] };

/** A batch that copies in one XML part holding `data`. */
const partBatch = (data: readonly number[]) =>
  decodedBatch([
    {
      type: "setPackageResources",
      expected: NO_RESOURCES,
      resources: NO_RESOURCES,
      relationships: UNCHANGED,
      media: UNCHANGED,
      copiedParts: {
        expected: "omitted",
        next: "present",
        entries: [
          {
            key: "word/people.xml",
            expected: { type: "absent" },
            next: {
              type: "present",
              value: {
                path: "word/people.xml",
                contentType: "application/xml",
                data,
              },
            },
          },
        ],
      },
    },
  ]);

const hiddenPart = (hidden: Hidden): number[] => {
  const declaration =
    hidden.signal === "declaration"
      ? `<?xml version="1.0" encoding="${hidden.encoding.toUpperCase()}"?>`
      : "";
  return encodePart(
    `${declaration}<w:root xmlns:w="${W_NAMESPACE}">${hiddenMarkup(hidden)}</w:root>`,
    hidden.encoding,
    hidden.signal === "bom",
  );
};

const hidingBatch = (hidden: Hidden) =>
  hidden.carrier === "part"
    ? partBatch(hiddenPart(hidden))
    : decodedBatch([
        {
          type: "replaceInline",
          story: "main",
          blockId: HOME.blockId,
          expected: [],
          content: [
            hidden.carrier === "preservedXml"
              ? {
                  type: "run",
                  content: [
                    {
                      type: "preservedXml",
                      xml: hiddenMarkup(hidden),
                      text: hidden.text,
                    },
                  ],
                }
              : {
                  type: "run",
                  content: [{ type: "text", text: hidden.text }],
                  preservedAttributes: [
                    {
                      namespace: W_NAMESPACE,
                      name: "author",
                      value: hidden.author,
                    },
                  ],
                },
          ],
        },
      ]);

type Lister = (batch: DocumentBatch) => {
  authors: ReadonlySet<string>;
  listing: "complete" | "opaque";
};

const hiddenAuthorLaw = (lister: Lister) =>
  fc.property(hiddenArbitrary, (hidden) => {
    const { authors, listing } = lister(hidingBatch(hidden));
    expect(listing === "opaque" || authors.has(hidden.author)).toBe(true);
    if (hidden.carrier === "keptAttribute" || !hidden.broken)
      expect(authors.has(hidden.author)).toBe(true);
    if (hidden.carrier === "part" && !hidden.broken)
      expect(listing).toBe("complete");
  });

/** The defect: the modelled `author` fields only, raw markup unread. */
const modelledOnly: Lister = (batch) => {
  const authors = new Set<string>();
  const visit = (value: unknown, key: string | undefined): void => {
    if (typeof value === "string" && key === "author") authors.add(value);
    if (typeof value !== "object" || value === null) return;
    for (const [field, child] of Object.entries(value)) visit(child, field);
  };
  visit(batch.ops, undefined);
  return { authors, listing: "complete" };
};

test("listBatchAuthors names an author hidden in raw markup, or says it cannot", async () => {
  await assertProperty(hiddenAuthorLaw(listBatchAuthors), {
    numRuns: 300,
    id: "canonical room host hidden authors",
  });
  const broken: Hidden = {
    carrier: "preservedXml",
    encoding: "utf-8",
    signal: "bom",
    author: "Eve",
    prefix: "w:",
    element: "ins",
    depth: 1,
    broken: true,
    text: "",
  };
  expect(listBatchAuthors(hidingBatch(broken)).listing).toBe("opaque");
  const caught = await runDetails(
    hiddenAuthorLaw(modelledOnly),
    propertyConfig({ numRuns: 100, endOnFailure: true }),
  );
  expect(caught.failed).toBe(true);
});

test("listBatchAuthors reads a part only in the encoding it signals", () => {
  const markup = `<w:root xmlns:w="${W_NAMESPACE}"><w:ins w:author="Eve"/></w:root>`;
  const listed = (data: readonly number[]) => listBatchAuthors(partBatch(data));
  const named: CanonicalBatchAuthors = {
    authors: new Set(["Eve"]),
    listing: "complete",
  };
  const opaque: CanonicalBatchAuthors = {
    authors: new Set(),
    listing: "opaque",
  };
  expect(listed(encodePart(markup, "utf-16le", true))).toEqual(named);
  expect(listed(encodePart(markup, "utf-16be", true))).toEqual(named);
  // A declaration naming another encoding than the bytes are in.
  for (const declared of ["UTF-16", "ISO-8859-1", "UTF-32"])
    expect(
      listed(
        encodePart(
          `<?xml version="1.0" encoding="${declared}"?>${markup}`,
          "utf-8",
          false,
        ),
      ),
    ).toEqual(opaque);
  // Four-byte and EBCDIC signatures, and UTF-16 cut mid-unit.
  expect(listed([0xff, 0xfe, 0x00, 0x00, 0x3c, 0x00, 0x00, 0x00])).toEqual(
    opaque,
  );
  expect(listed([0x4c, 0x6f, 0xa7, 0x94])).toEqual(opaque);
  expect(listed(encodePart(markup, "utf-16le", true).slice(0, -1))).toEqual(
    opaque,
  );
  // UTF-16 without a signal does not read as UTF-8, so it is opaque.
  expect(listed(encodePart(markup, "utf-16le", false))).toEqual(opaque);
  // An XML part must decode without replacement characters.
  expect(listed([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])).toEqual(
    opaque,
  );
});

test("typed text never makes the listing opaque", async () => {
  await assertProperty(
    fc.property(fc.string({ maxLength: 24 }), (text) => {
      const batch = decodedBatch([
        {
          type: "insertText",
          at: HOME,
          text: `${text}<w:ins w:author="Mallory">${text}`,
          runProps: "inherit",
        },
      ]);
      expect(listBatchAuthors(batch)).toEqual({
        authors: new Set(),
        listing: "complete",
      });
    }),
    { numRuns: 100, id: "canonical room host typed text" },
  );
});
