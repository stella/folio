import { panic, Result } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import { EditorState } from "prosemirror-state";

import {
  type EditorIntent,
  OP_STORIES,
  paragraphLength,
} from "@stll/docx-core/ops";

import type { ArbitraryValue } from "../../../../test/arbitraryValue";
import { itemAt } from "../../../../test/itemAt";
import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { canonicalSnapshotId } from "../canonical/canonicalRoomBase";
import {
  type CanonicalCommit,
  type CanonicalSession,
  type CanonicalSessionError,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { readModel } from "../types/documentModel";
import {
  at,
  documentText,
  expectIdenticalSaves,
  paragraphs,
} from "./__tests__/canonicalPeerEdits";
import {
  type CanonicalCollaboration,
  type CanonicalCollaborationEvent,
  joinCanonicalRoom,
} from "./canonicalCollaboration";
import { createCanonicalMemoryRoom } from "./canonicalRoomTransport";

setDefaultTimeout(propertyTestTimeout(180_000));

/*
 * Two or three peers edit the same few paragraphs through one in-memory room
 * with the edits an editor makes (typing, erasing, replacing, splitting,
 * adding and removing paragraphs), and undo and redo them while the others'
 * edits arrive, delayed and reordered. Every character is typed once, so the
 * text says whose edit survived:
 *
 * - an undo takes away no character another peer typed, and a redo only what
 *   the peer had removed itself;
 * - each sequenced batch takes away only the characters its author saw it
 *   take away, and brings every character its author saw it bring, whatever
 *   was sequenced in between;
 * - once the network is drained, every peer holds the room's document, and
 *   every edit was sequenced or reported as refused.
 */

const FIRST_CHAR = 0x4e00;
const PEER_CHARS = 0x400;
const TYPED = 3;
const MAX_PEERS = 3;
const SEED_TEXTS = ["abcdefgh", "ijklmnop"] as const;

const KINDS = [
  "type",
  "type",
  "type",
  "erase",
  "replace",
  "split",
  "insertParagraph",
  "deleteParagraph",
  "undo",
  "undo",
  "undo",
  "redo",
  "redo",
] as const;
type Kind = (typeof KINDS)[number];

const commandArbitrary = fc.oneof(
  {
    weight: 6,
    arbitrary: fc.record({
      type: fc.constant("edit" as const),
      peer: fc.nat({ max: MAX_PEERS - 1 }),
      kind: fc.constantFrom(...KINDS),
      paragraph: fc.nat({ max: 3 }),
      offset: fc.nat({ max: 16 }),
    }),
  },
  {
    weight: 5,
    arbitrary: fc.record({
      type: fc.constant("deliver" as const),
      seed: fc.nat(),
    }),
  },
  { weight: 2, arbitrary: fc.constant({ type: "drain" as const }) },
);
type Command = ArbitraryValue<typeof commandArbitrary>;

type Peer = {
  index: number;
  session: CanonicalSession;
  state: EditorState;
  collaboration: CanonicalCollaboration;
  events: CanonicalCollaborationEvent[];
  typed: number;
  /** Every character this peer's own edits removed. */
  removed: Set<string>;
  /** Another peer's text arrived since this peer's last edit. */
  heardText: boolean;
};

/** What a batch did to the text where its author made it. */
type TextChange = { gone: ReadonlySet<string>; added: ReadonlySet<string> };

type Coverage = { undoneOverPeers: number; redoneOverPeers: number };
const emptyCoverage = (): Coverage => ({
  undoneOverPeers: 0,
  redoneOverPeers: 0,
});

const without = (text: string, other: string): Set<string> => {
  const kept = new Set(other);
  return new Set([...text].filter((char) => char !== "\n" && !kept.has(char)));
};
const changeOf = (before: string, after: string): TextChange => ({
  gone: without(before, after),
  added: without(after, before),
});
const typedBy = (char: string, peer: number): boolean => {
  const code = (char.codePointAt(0) ?? 0) - FIRST_CHAR;
  return code >= peer * PEER_CHARS && code < (peer + 1) * PEER_CHARS;
};
const outside = (
  chars: Iterable<string>,
  allowed: ReadonlySet<string>,
): string[] => [...chars].filter((char) => !allowed.has(char));

let seedBytes: Uint8Array | undefined;
const seed = async (): Promise<Uint8Array> => {
  seedBytes ??= (
    await prepareCanonicalDocxInput(
      await createDocx({
        package: {
          document: {
            content: SEED_TEXTS.map((text) => ({
              type: "paragraph" as const,
              content: [
                {
                  type: "run" as const,
                  content: [{ type: "text" as const, text }],
                },
              ],
            })),
          },
        },
      }),
    )
  ).unwrap();
  return seedBytes;
};

/** Let every promise continuation run: the controller's answers and leases. */
const settle = () => new Promise<void>((resolve) => setImmediate(resolve));

const typedText = (peer: Peer): string =>
  Array.from({ length: TYPED }, () =>
    String.fromCodePoint(FIRST_CHAR + peer.index * PEER_CHARS + peer.typed++),
  ).join("");

type EditCommand = Extract<Command, { type: "edit" }>;

const intentOf = (
  peer: Peer,
  {
    kind,
    paragraph,
    offset,
  }: EditCommand & { kind: Exclude<Kind, "undo" | "redo"> },
): EditorIntent | undefined => {
  const list = paragraphs(readModel(peer.session.document));
  const target = list.at(paragraph % list.length);
  const blockId = target?.paraId;
  if (target === undefined || blockId === undefined)
    return panic("Every paragraph has an id.");
  const length = paragraphLength(target);
  const from = at(blockId, offset % (length + 1));
  const to = at(blockId, Math.min(length, from.offset + TYPED));
  switch (kind) {
    case "type":
      return { type: "replaceText", from, to: from, text: typedText(peer) };
    case "erase":
    case "replace":
      if (from.offset === to.offset) return undefined;
      return {
        type: "replaceText",
        from,
        to,
        text: kind === "erase" ? "" : typedText(peer),
      };
    case "split": {
      const fresh = peer.session.freshBlockIds([1]).unwrap();
      const newBlockId = itemAt(itemAt(fresh, 0), 0);
      return { type: "splitParagraph", at: from, newBlockId };
    }
    case "insertParagraph":
      return {
        type: "insertParagraphs",
        story: OP_STORIES.MAIN,
        at: { type: "after", blockId },
        paragraphs: [
          {
            type: "paragraph",
            content: [
              {
                type: "run",
                content: [{ type: "text", text: typedText(peer) }],
              },
            ],
          },
        ],
      };
    case "deleteParagraph":
      if (list.length < 2) return undefined;
      return {
        type: "deleteParagraphs",
        story: OP_STORIES.MAIN,
        blockIds: [blockId],
      };
    default: {
      const exhaustive: never = kind;
      return exhaustive;
    }
  }
};

const simulate = async (
  peersCount: number,
  commands: readonly Command[],
  coverage: Coverage,
): Promise<void> => {
  const bytes = await seed();
  const parse = () =>
    parseDocx(bytes, { preloadFonts: false, detectVariables: false });
  const snapshot = await canonicalSnapshotId(bytes);
  const hops: (() => void)[] = [];
  const room = createCanonicalMemoryRoom({
    document: readModel(
      createCanonicalSession(await parse()).unwrap().document,
    ),
    snapshot,
    schedule: (hop) => hops.push(hop),
  });
  const changes = new Map<string, TextChange>();
  const peers: Peer[] = [];

  const join = async (index: number): Promise<void> => {
    const actor = `actor-${index}`;
    const document = await parse();
    const events: CanonicalCollaborationEvent[] = [];
    const self: { state?: EditorState; peer?: Peer } = {};
    let ops = 0;
    const collaboration = (
      await joinCanonicalRoom({
        transport: room.connect(),
        actor,
        snapshot,
        onEvent: (event) => events.push(event),
        open: (idLease) =>
          createCanonicalSession(document, undefined, {
            idLease,
            newOpId: () => `${actor}-${ops++}`,
          }).map((session) => {
            self.state = EditorState.create({ doc: session.projection.doc });
            return {
              session,
              editor: {
                state: () =>
                  self.peer?.state ?? self.state ?? panic("No state."),
                publish: (commit: CanonicalCommit) => {
                  const peer = self.peer ?? panic("No peer.");
                  const before = documentText(readModel(session.document));
                  const opIds: string[] = [];
                  // The session types again text a refused edit took with it.
                  const off = session.onCommitted(({ batches, origin }) => {
                    if (origin !== "remote")
                      for (const { opId } of batches) opIds.push(opId);
                  });
                  const published = publishCanonicalProjection({
                    state: peer.state,
                    commit,
                    session,
                  });
                  off();
                  if (published.isErr()) return published;
                  peer.state = published.value.state;
                  const change = changeOf(
                    before,
                    documentText(readModel(session.document)),
                  );
                  for (const opId of opIds) changes.set(opId, change);
                  if (commit.origin === "remote" && change.added.size > 0)
                    peer.heardText = true;
                  return Result.ok(undefined);
                },
              },
            };
          }),
      })
    ).unwrap();
    const peer: Peer = {
      index,
      session: collaboration.session,
      state: self.state ?? panic("The peer opened its session."),
      collaboration,
      events,
      typed: 0,
      removed: new Set(),
      heardText: false,
    };
    self.peer = peer;
    peers.push(peer);
  };

  const publish = (
    peer: Peer,
    prepared: Result<CanonicalCommit, CanonicalSessionError>,
  ): TextChange | undefined => {
    if (prepared.isErr()) return undefined;
    const before = documentText(readModel(peer.session.document));
    const opIds: string[] = [];
    const off = peer.session.onCommitted(({ batches }) => {
      for (const { opId } of batches) opIds.push(opId);
    });
    peer.state = publishCanonicalProjection({
      state: peer.state,
      commit: prepared.value,
      session: peer.session,
    }).unwrap().state;
    off();
    const change = changeOf(
      before,
      documentText(readModel(peer.session.document)),
    );
    for (const opId of opIds) changes.set(opId, change);
    return change;
  };

  const edit = (peer: Peer, command: EditCommand): void => {
    const { kind } = command;
    switch (kind) {
      case "undo": {
        if (!peer.session.canUndo) return;
        const change = publish(peer, peer.session.prepareUndo(peer.state));
        if (change === undefined) return;
        expect(
          [...change.gone].filter((char) => !typedBy(char, peer.index)),
        ).toEqual([]);
        if (peer.heardText) coverage.undoneOverPeers += 1;
        return;
      }
      case "redo": {
        if (!peer.session.canRedo) return;
        const change = publish(peer, peer.session.prepareRedo(peer.state));
        if (change === undefined) return;
        expect(outside(change.gone, peer.removed)).toEqual([]);
        if (peer.heardText) coverage.redoneOverPeers += 1;
        return;
      }
      default: {
        const intent = intentOf(peer, { ...command, kind });
        if (intent === undefined) return;
        const change = publish(
          peer,
          peer.session.prepareIntent(peer.state, intent),
        );
        if (change === undefined) return;
        for (const char of change.gone) peer.removed.add(char);
        peer.heardText = false;
      }
    }
  };

  const deliver = async (index: number): Promise<void> => {
    const before = documentText(room.document);
    const headRev = room.headRev;
    hops.splice(index, 1).at(0)?.();
    if (room.headRev > headRev) {
      expect(room.headRev).toBe(headRev + 1);
      const made = changes.get(room.journal.at(-1)?.opId ?? "");
      if (made === undefined) return panic("A batch nobody made.");
      const after = documentText(room.document);
      expect(outside(changeOf(before, after).gone, made.gone)).toEqual([]);
      expect(outside(made.added, new Set(after))).toEqual([]);
    }
    await settle();
  };
  const drain = async (): Promise<void> => {
    for (let steps = 0; hops.length > 0; steps += 1) {
      expect(steps).toBeLessThan(20_000);
      await deliver(0);
    }
  };

  for (let index = 0; index < peersCount; index += 1) await join(index);
  await settle();
  for (const command of commands) {
    switch (command.type) {
      case "edit":
        edit(itemAt(peers, command.peer % peersCount), command);
        await settle();
        break;
      case "deliver":
        if (hops.length > 0) await deliver(command.seed % hops.length);
        break;
      case "drain":
        await drain();
        break;
      default: {
        const exhaustive: never = command;
        return exhaustive;
      }
    }
  }
  await drain();

  const sequenced = new Set(room.journal.map(({ opId }) => opId));
  const refused = new Set(
    peers.flatMap(({ events }) =>
      events.flatMap((event) =>
        event.type === "localEditRefused" ? [event.opId] : [],
      ),
    ),
  );
  for (const opId of changes.keys())
    expect(sequenced.has(opId) || refused.has(opId)).toBe(true);
  const text = documentText(room.document);
  const ids = paragraphs(room.document).map(({ paraId }) => paraId);
  for (const { session, collaboration, events } of peers) {
    expect(events.filter(({ type }) => type === "stopped")).toEqual([]);
    expect(collaboration.pending).toEqual([]);
    expect(collaboration.headRev).toBe(room.headRev);
    const document = readModel(session.document);
    expect(documentText(document)).toBe(text);
    expect(paragraphs(document).map(({ paraId }) => paraId)).toEqual(ids);
  }
  await expectIdenticalSaves(peers.map(({ session }) => session));
};

const law = (coverage: Coverage) =>
  fc.asyncProperty(
    fc.integer({ min: 2, max: MAX_PEERS }),
    fc.array(commandArbitrary, { minLength: 10, maxLength: 40 }),
    async (peersCount, commands) => simulate(peersCount, commands, coverage),
  );

const edit = (peer: number, kind: Kind, offset = 0): Command => ({
  type: "edit",
  peer,
  kind,
  paragraph: 0,
  offset,
});
const DRAIN: Command = { type: "drain" };

const RACES: [number, Command[]][] = [
  // Peer 1 types inside what peer 0 typed, which peer 0 undoes and redoes.
  [2, [edit(0, "type", 4), DRAIN, edit(1, "type", 5), DRAIN]],
  // The same, the typing still on its way when peer 0 undoes.
  [2, [edit(0, "type", 4), DRAIN, edit(1, "type", 5)]],
  // Peer 1 types elsewhere in the paragraph peer 0 replaced text in.
  [2, [edit(0, "replace", 4), DRAIN, edit(1, "type", 0), DRAIN]],
  // Peer 1 types in text whose removal peer 0 undid and then redoes.
  [2, [edit(0, "erase", 2), edit(0, "undo"), DRAIN, edit(1, "type", 3), DRAIN]],
  // Peer 1 types in the paragraph peer 0's split made.
  [2, [edit(0, "split", 4), DRAIN, edit(1, "type", 1), DRAIN]],
];
/** Each race, after which peer 0 undoes, redoes and undoes again. */
const EXAMPLES = RACES.map(([peersCount, commands]): [number, Command[]] => [
  peersCount,
  [
    ...commands,
    edit(0, "undo"),
    edit(0, "redo"),
    DRAIN,
    edit(0, "undo"),
    DRAIN,
  ],
]);

test("undo and redo keep the text other peers typed in between", async () => {
  await assertProperty(law(emptyCoverage()), {
    numRuns: 25,
    examples: EXAMPLES,
    id: "undo and redo keep other peers text",
  });
  const coverage = emptyCoverage();
  await checkCoverageSample(law(coverage), 12, {
    map: ([, commands], index) => {
      const [peersCount, race] = itemAt(EXAMPLES, index % EXAMPLES.length);
      return [peersCount, [...race, ...commands]] satisfies [number, Command[]];
    },
  });
  expect(coverage.undoneOverPeers).toBeGreaterThan(0);
  expect(coverage.redoneOverPeers).toBeGreaterThan(0);
});
