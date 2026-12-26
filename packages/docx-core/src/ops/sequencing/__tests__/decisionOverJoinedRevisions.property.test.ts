import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../../test/arbitraryValue";
import { checkCoverageSample } from "../../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import type { Deletion, ParagraphContent, Run } from "../../../model/content";
import { type Document, NO_READER_CAPTURES } from "../../../model/document";
import { equalForStaleness } from "../../equality";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../../types";
import { createClient } from "../client";
import type { DocumentBatch, SequencedBatch } from "../envelope";
import { createSequencer } from "../sequencer";

/*
 * Two reviewers decide changes of one paragraph at once. Resolving a change
 * joins the pieces of another change on its two sides, and one id then
 * stands for them all. A decision made on one piece must not decide the
 * others with it, nor be lost with the id it named.
 */

/** A `cut` is an insertion that records the change it was made inside. */
type Piece = { kind: "insertion" | "cut" | "deletion" | "text" | "nested" };

const piece = fc.constantFrom<Piece["kind"]>(
  "insertion",
  "cut",
  "deletion",
  "deletion",
  "text",
  "nested",
);
const decision = fc.constantFrom<RevisionDecision>(
  REVISION_DECISIONS.ACCEPT,
  REVISION_DECISIONS.REJECT,
);
const choice = fc.record({
  decision,
  /** The revisions decided, as places among the paragraph's own. */
  picks: fc.uniqueArray(fc.nat({ max: 7 }), { minLength: 1, maxLength: 3 }),
});
const scenario = fc.record({
  pieces: fc.array(piece, { minLength: 2, maxLength: 5 }),
  first: choice,
  second: choice,
});
type Scenario = ArbitraryValue<typeof scenario>;

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});
const info = (id: number, author: string) => ({
  id,
  author,
  date: "2026-01-01T00:00:00Z",
});

/** One letter a piece; deletions are one author's, insertions another's. */
const baseOf = (kinds: Scenario["pieces"]) => {
  const content: ParagraphContent[] = [];
  /** What each revision's text is, and what deciding it does to it. */
  const owners = new Map<string, { insertion?: number; deletion?: number }>();
  let next = 10;
  for (const [index, kind] of kinds.entries()) {
    const letter = "abcdefgh".charAt(index);
    if (kind === "text") {
      owners.set(letter, {});
      content.push(run(letter));
      continue;
    }
    const deletionId =
      kind === "insertion" || kind === "cut" ? undefined : next++;
    const insertionId = kind === "deletion" ? undefined : next++;
    owners.set(letter, {
      ...(insertionId === undefined ? {} : { insertion: insertionId }),
      ...(deletionId === undefined ? {} : { deletion: deletionId }),
    });
    const inner: Run | Deletion =
      deletionId === undefined
        ? run(letter)
        : {
            type: "deletion",
            info: info(deletionId, "remover"),
            content: [run(letter)],
          };
    if (insertionId !== undefined)
      content.push({
        type: "insertion",
        info: info(insertionId, "writer"),
        content: [inner],
        ...(kind === "cut"
          ? { resolutionJoins: { before: 0, after: 0, remove: 1 } }
          : {}),
      });
    else content.push(inner);
  }
  const document: Document = {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: {
        content: [{ type: "paragraph", paraId: "00000001", content }],
      },
    },
  };
  return {
    document,
    owners,
    ids: Array.from({ length: next - 10 }, (_, index) => 10 + index),
  };
};

const batchOf = (
  opId: string,
  { decision: decided, picks }: Scenario["first"],
  ids: readonly number[],
): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor: opId,
  baseRev: 0,
  ops: [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      decision: decided,
      revisionIds: [
        ...new Set(picks.map((pick) => ids.at(pick % ids.length) ?? 0)),
      ],
    },
  ],
});

/** Each letter still in the document, with whether a deletion holds it. */
const lettersIn = (document: Document) => {
  const letters = new Map<string, { inserted: boolean; deleted: boolean }>();
  const walk = (
    items: readonly ParagraphContent[],
    inserted: boolean,
    deleted: boolean,
  ): void => {
    for (const item of items) {
      if (item.type === "run")
        for (const leaf of item.content)
          for (const letter of leaf.type === "text" ? leaf.text : "")
            letters.set(letter, { inserted, deleted });
      if (item.type === "insertion") walk(item.content, true, deleted);
      if (item.type === "deletion") walk(item.content, inserted, true);
    }
  };
  for (const block of document.package.document.content)
    if (block.type === "paragraph") walk(block.content, false, false);
  return letters;
};

/** What each letter comes to when exactly the named revisions are decided. */
const expectedLetters = (
  owners: ReturnType<typeof baseOf>["owners"],
  decided: ReadonlyMap<number, RevisionDecision>,
) => {
  const letters = new Map<string, { inserted: boolean; deleted: boolean }>();
  for (const [letter, { insertion, deletion }] of owners) {
    const inserted =
      insertion === undefined ? undefined : decided.get(insertion);
    const deleted = deletion === undefined ? undefined : decided.get(deletion);
    if (inserted === "reject" || deleted === "accept") continue;
    letters.set(letter, {
      inserted: insertion !== undefined && inserted === undefined,
      deleted: deletion !== undefined && deleted === undefined,
    });
  }
  return letters;
};

type Reached = { accepted: number; refused: number };

const settled = (picked: Scenario, order: "forward" | "backward") => {
  const { document, ids, owners } = baseOf(picked.pieces);
  const batches = [
    batchOf("first", picked.first, ids),
    batchOf("second", picked.second, ids),
  ];
  const [lead, late] = order === "forward" ? batches : batches.toReversed();
  if (lead === undefined || late === undefined)
    throw new Error("Two decisions are made.");
  const sequencer = createSequencer(document);
  const client = createClient(document);
  expect(client.enqueue(late).isOk()).toBe(true);
  expect(sequencer.submit(lead).type).toBe("ack");
  const broadcast: SequencedBatch | undefined = sequencer.broadcasts.at(-1);
  if (broadcast === undefined) throw new Error("The decision is broadcast.");
  client.receiveBroadcast(JSON.parse(JSON.stringify(broadcast))).unwrap();
  const accepted = sequencer.submit(late).type === "ack";
  // The author's own client answers as the authority does.
  expect(client.pending.length === 1).toBe(accepted);
  const decided = new Map<number, RevisionDecision>();
  for (const batch of accepted ? [lead, late] : [lead])
    for (const op of batch.ops)
      if (op.type === DOCUMENT_OP_TYPES.RESOLVE_REVISION)
        for (const id of op.revisionIds) decided.set(id, op.decision);
  // Exactly what was decided is: nothing more, and nothing lost.
  expect([...lettersIn(sequencer.document)]).toEqual([
    ...expectedLetters(owners, decided),
  ]);
  expect(equalForStaleness(client.document, sequencer.document)).toBe(true);
  return { accepted };
};

const law = (reached: Reached = { accepted: 0, refused: 0 }) =>
  fc.property(scenario, (picked) => {
    if (baseOf(picked.pieces).ids.length === 0) return;
    // Each order leaves exactly the text and changes its accepted decisions
    // say, so two accepted orders leave the same ones.
    for (const order of ["forward", "backward"] as const)
      if (settled(picked, order).accepted) reached.accepted += 1;
      else reached.refused += 1;
  });

const NUM_RUNS = 400;

describe("two concurrent decisions in one paragraph", () => {
  test(
    "decide exactly the changes they name, in either order",
    async () => {
      await assertProperty(law(), {
        id: "a decision over one that joined revisions",
        numRuns: NUM_RUNS,
      });
      const reached: Reached = { accepted: 0, refused: 0 };
      await checkCoverageSample(law(reached), NUM_RUNS);
      expect(reached.accepted).toBeGreaterThan(100);
      expect(reached.refused).toBeGreaterThan(10);
    },
    propertyTestTimeout(30_000),
  );

  const { ACCEPT, REJECT } = REVISION_DECISIONS;
  const removing = { decision: REJECT, picks: [1] };
  // Rejecting an insertion (11) made inside one deletion joins its pieces, so
  // a decision on one of them would decide both. Two deletions that only
  // stand on its two sides are changes of their own, though their author and
  // date are the same, and stay so.
  test.each([
    { name: "one piece", between: "cut", picks: [0], accepted: false },
    { name: "the other piece", between: "cut", picks: [2], accepted: false },
    { name: "both pieces", between: "cut", picks: [0, 2], accepted: true },
    { name: "the first", between: "insertion", picks: [0], accepted: true },
    { name: "the second", between: "insertion", picks: [2], accepted: true },
    { name: "both", between: "insertion", picks: [0, 2], accepted: true },
  ] as const)(
    "a decision on $name of two deletions around a rejected $between",
    ({ between, picks, accepted }) => {
      const second = { decision: ACCEPT, picks: [...picks] };
      const pieces: Scenario["pieces"] = ["deletion", between, "deletion"];
      const picked: Scenario = { pieces, first: removing, second };
      expect(settled(picked, "forward").accepted).toBe(accepted);
      expect(settled(picked, "backward").accepted).toBe(true);
    },
  );

  // A room can hold decisions made when the two deletions became one record
  // under the first one's id. Every peer that reads such a history decides
  // just the change it names, and all of them end in one document.
  test("a decision of an earlier history ends alike on every peer", () => {
    const { document, ids } = baseOf(["deletion", "insertion", "deletion"]);
    const history = [
      batchOf("first", { decision: REJECT, picks: [1] }, ids),
      {
        ...batchOf("second", { decision: ACCEPT, picks: [0] }, ids),
        baseRev: 1,
      },
    ];
    const sequencer = createSequencer(document);
    const following = createClient(document);
    const deciding = createClient(document);
    const own = batchOf("own", { decision: ACCEPT, picks: [2] }, ids);
    expect(deciding.enqueue(own).isOk()).toBe(true);
    for (const batch of history) {
      expect(sequencer.submit(batch).type).toBe("ack");
      const broadcast = sequencer.broadcasts.at(-1);
      if (broadcast === undefined) throw new Error("It is broadcast.");
      for (const client of [following, deciding])
        client.receiveBroadcast(JSON.parse(JSON.stringify(broadcast))).unwrap();
    }
    expect([...lettersIn(sequencer.document)]).toEqual([
      ["c", { inserted: false, deleted: true }],
    ]);
    expect(equalForStaleness(following.document, sequencer.document)).toBe(
      true,
    );
    expect(sequencer.submit(own).type).toBe("ack");
    const last = sequencer.broadcasts.at(-1);
    if (last === undefined) throw new Error("It is broadcast.");
    for (const client of [following, deciding])
      client.receiveBroadcast(JSON.parse(JSON.stringify(last))).unwrap();
    expect([...lettersIn(sequencer.document)]).toEqual([]);
    for (const client of [following, deciding])
      expect(equalForStaleness(client.document, sequencer.document)).toBe(true);
  });
});
