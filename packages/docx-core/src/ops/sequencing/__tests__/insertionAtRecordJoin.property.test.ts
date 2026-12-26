import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../../test/arbitraryValue";
import { checkCoverageSample } from "../../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import type { Paragraph, ParagraphContent, Run } from "../../../model/content";
import { type Document, NO_READER_CAPTURES } from "../../../model/document";
import { storyBody, storyParagraphs } from "../../blocks";
import { equalForStaleness } from "../../equality";
import { zeroWidthLeavesAt } from "../../leaves";
import { paragraphLength, paragraphLogicalText } from "../../offsets";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type TextPosition,
} from "../../types";
import { applyBatch } from "../applyBatch";
import {
  type DocumentBatch,
  parseDocumentBatch,
  type SequencedBatch,
} from "../envelope";
import { isYieldingSeam } from "../inlineTransform";
import { PAIR_RULES, type PairRules } from "../pairRules";
import { rebaseBatch } from "../rebase";
import type { BatchSplitLengths } from "../transform";

/*
 * Content inserted beside a paragraph join that merges records, with
 * zero-width leaves on either side of the boundary and more edits after the
 * join. The seam a rebase gives the insertion joins it to the records across
 * the boundary, and never costs the insertion its acceptance.
 */

const FIRST = "00000001";
const SECOND = "00000002";
const NEXT = "00000003";
const { MAIN } = OP_STORIES;

const run = (...content: Run["content"]): Run => ({ type: "run", content });
const text = (value: string) => ({ type: "text" as const, text: value });
const PAGE_BREAK = { type: "renderedPageBreak" } as const;

/**
 * What stands between a paragraph's text and the boundary. A join merges the
 * two records at it, so a marker is followed by a run of its own there.
 */
const EDGES = [
  "none",
  "breakInRun",
  "breakInOwnRun",
  "bookmarkStart",
  "bookmarkEnd",
  "commentRangeStart",
  "commentRangeEnd",
] as const;
type Edge = (typeof EDGES)[number];

/** A paragraph's text run and what follows it, up to the boundary. */
const contentUpTo = (words: string, edge: Edge, id: number) => {
  switch (edge) {
    case "none":
      return { run: [text(words)], beside: [] };
    case "breakInRun":
      return { run: [text(words), PAGE_BREAK], beside: [] };
    case "breakInOwnRun":
      return { run: [text(words)], beside: [run(PAGE_BREAK)] };
    case "bookmarkStart":
      return {
        run: [text(words)],
        beside: [
          { type: edge, id, name: `mark${id}` } as const,
          run(PAGE_BREAK),
        ],
      };
    case "bookmarkEnd":
    case "commentRangeStart":
    case "commentRangeEnd":
      return {
        run: [text(words)],
        beside: [{ type: edge, id } as const, run(PAGE_BREAK)],
      };
    default:
      return edge satisfies never;
  }
};

const paragraph = (
  paraId: string,
  content: readonly ParagraphContent[],
): Paragraph => ({ type: "paragraph", paraId, content: [...content] });

const TAIL_KINDS = [
  "delete",
  "trackedDelete",
  "split",
  "splitInline",
  "seam",
  "format",
  "insert",
  "insertText",
  "joinNext",
  "insertParagraph",
  "deleteNext",
  "undoJoin",
] as const;

const tailEdit = fc.record({
  kind: fc.constantFrom(...TAIL_KINDS),
  at: fc.nat({ max: 7 }),
  width: fc.integer({ min: 1, max: 3 }),
});

const edge = fc.oneof(
  { weight: 2, arbitrary: fc.constant("none" as const) },
  { weight: 3, arbitrary: fc.constantFrom(...EDGES) },
);

const scenario = fc.record({
  first: fc.constantFrom("a", "ca"),
  firstEdge: edge,
  second: fc.constantFrom("b", "bd"),
  secondEdge: edge,
  /** Two merge the texts as well, where both runs end in one. */
  depth: fc.constantFrom(1, 1, 2),
  half: fc.constantFrom("first" as const, "second" as const),
  distance: fc.nat({ max: 1 }),
  /** The gap among the zero-width leaves at the insertion's offset. */
  leaf: fc.nat({ max: 2 }),
  bold: fc.boolean(),
  /** Whether the insertion joins its own run to alike neighbours, as typing does. */
  typed: fc.boolean(),
  tail: fc.array(tailEdit, { maxLength: 3 }),
  /** The join and its tail as one batch, or a batch each. */
  together: fc.boolean(),
});

type Scenario = ArbitraryValue<typeof scenario>;

const baseOf = (picked: Scenario): Document => {
  const first = contentUpTo(picked.first, picked.firstEdge, 1);
  const second = contentUpTo(picked.second, picked.secondEdge, 2);
  return {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: {
        content: [
          paragraph(FIRST, [run(...first.run), ...first.beside]),
          paragraph(SECOND, [
            ...second.beside.toReversed(),
            run(...second.run.toReversed()),
          ]),
          paragraph(NEXT, [run(text("next"))]),
        ],
      },
    },
  };
};

const paragraphIn = (document: Document, paraId: string) =>
  storyParagraphs(storyBody(document, MAIN)).find(
    ({ paragraph: candidate }) => candidate.paraId === paraId,
  )?.paragraph;

const batchOf = (
  opId: string,
  baseRev: number,
  ops: readonly DocumentOp[],
): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor: opId,
  baseRev,
  ops,
});

const contentAt = (
  at: TextPosition,
  value: string,
  bold: boolean,
): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
  at,
  slice: {
    openStart: 0,
    openEnd: 0,
    content: [
      {
        type: "run",
        ...(bold ? { formatting: { bold: true } } : {}),
        content: [text(value)],
      },
    ],
  },
  newIds: { revision: [], control: [] },
});

const seamAt = (at: TextPosition): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.JOIN_INLINE,
  at,
  depth: 2,
  ifAlike: true,
});

/** The insertion a scenario names, against the base. */
const insertionOf = (
  base: Document,
  { half, distance, leaf, bold, typed }: Scenario,
): readonly DocumentOp[] => {
  const blockId = half === "first" ? FIRST : SECOND;
  const target = paragraphIn(base, blockId);
  if (target === undefined) throw new Error("Both paragraphs are in the base.");
  const length = paragraphLength(target);
  const offset = half === "first" ? Math.max(0, length - distance) : distance;
  const leaves = zeroWidthLeavesAt(target.content, offset).length;
  const at = {
    story: MAIN,
    blockId,
    offset,
    zeroWidthBefore: leaf % (leaves + 1),
  };
  return [
    contentAt(at, "x", bold),
    ...(typed
      ? [seamAt({ ...at, offset: offset + 1, zeroWidthBefore: 0 }), seamAt(at)]
      : []),
  ];
};

/** An edit after the join, or undefined when the document has no place for it. */
const tailOps = (
  document: Document,
  { kind, at: place, width }: ArbitraryValue<typeof tailEdit>,
  serial: number,
  undo: readonly DocumentOp[],
): readonly DocumentOp[] | undefined => {
  const target = paragraphIn(document, SECOND);
  if (target === undefined) return undefined;
  const length = paragraphLength(target);
  const at = {
    story: MAIN,
    blockId: SECOND,
    offset: place % (length + 1),
    zeroWidthBefore: 0,
  };
  const range = {
    from: { story: MAIN, blockId: SECOND, offset: at.offset },
    to: {
      story: MAIN,
      blockId: SECOND,
      offset: Math.min(length, at.offset + width),
    },
  };
  const empty = range.from.offset === range.to.offset;
  const newBlockId = `0000A00${serial}`;
  switch (kind) {
    case "delete":
      return empty
        ? undefined
        : [{ type: DOCUMENT_OP_TYPES.DELETE_RANGE, ...range }];
    case "trackedDelete":
      return empty
        ? undefined
        : [
            {
              type: DOCUMENT_OP_TYPES.DELETE_RANGE,
              ...range,
              revision: {
                id: 900 + serial * 20,
                author: "reviewer",
                date: "2026-01-01T00:00:00.000Z",
              },
              newIds: {
                revision: Array.from(
                  { length: 8 },
                  (_, index) => 901 + serial * 20 + index,
                ),
                control: [],
              },
            },
          ];
    case "split":
      return [{ type: DOCUMENT_OP_TYPES.SPLIT_BLOCK, at, newBlockId }];
    case "splitInline":
      return [{ type: DOCUMENT_OP_TYPES.SPLIT_INLINE, at, depth: 1 }];
    case "seam":
      return [seamAt(at)];
    case "format":
      return empty
        ? undefined
        : [
            {
              type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
              ...range,
              patch: { bold: true },
            },
          ];
    case "insert":
      return [contentAt(at, "y", false)];
    case "insertText":
      return [
        {
          type: DOCUMENT_OP_TYPES.INSERT_TEXT,
          at,
          text: "z",
          runProps: "inherit",
        },
      ];
    case "joinNext":
      return [
        {
          type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
          story: MAIN,
          blockId: SECOND,
          nextBlockId: NEXT,
          depth: 1,
        },
      ];
    case "insertParagraph":
      return [
        {
          type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
          story: MAIN,
          at: { type: "after", blockId: SECOND },
          blocks: [paragraph(newBlockId, [run(text("new"))])],
        },
      ];
    case "deleteNext":
      return [
        {
          type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
          story: MAIN,
          blockIds: [NEXT],
        },
      ];
    case "undoJoin":
      return undo;
    default:
      return kind satisfies never;
  }
};

/** Production's rules, but for the seam a rebase gives an insertion. */
const WITHOUT_SEAM: PairRules = {
  ...PAIR_RULES,
  transformInlinePair: (pair) =>
    PAIR_RULES.transformInlinePair(pair)?.map((ops) =>
      ops.filter((op) => !isYieldingSeam(op)),
    ),
};

/** A batch with the paragraph lengths its splits found, as its receivers measure them. */
type MeasuredBatch = SequencedBatch & { splitLengths: BatchSplitLengths };

/** The insertion after everything the authority sequenced, or undefined when refused. */
const rebasedOver = (
  insertion: DocumentBatch,
  sequenced: readonly MeasuredBatch[],
  document: Document,
  rules: PairRules,
): { ops: readonly DocumentOp[]; document: Document } | undefined => {
  let pending = insertion;
  for (const remote of sequenced) {
    const moved = rebaseBatch(pending, [remote], {
      rules,
      splitLengths: [remote.splitLengths],
    });
    if (moved.isErr()) return undefined;
    // A pending batch crosses the wire between any two broadcasts.
    pending = parseDocumentBatch(JSON.stringify(moved.value)).unwrap();
  }
  const applied = applyBatch(document, pending.ops);
  return applied.isErr()
    ? undefined
    : { ops: pending.ops, document: applied.value.document };
};

/** The insertion first, then each sequenced batch rebased over it. */
const insertionFirst = (
  base: Document,
  insertion: DocumentBatch,
  sequenced: readonly MeasuredBatch[],
  history: readonly Document[],
): Document | undefined => {
  const first = applyBatch(base, insertion.ops).unwrap();
  let { document } = first;
  let mine: SequencedBatch = {
    ...insertion,
    revision: 1,
    effects: first.effects,
  };
  for (const [index, remote] of sequenced.entries()) {
    const moved = rebaseBatch(remote, [mine], {
      rules: PAIR_RULES,
      order: "before",
    });
    if (moved.isErr()) return undefined;
    const applied = applyBatch(document, moved.value.ops);
    if (applied.isErr()) return undefined;
    ({ document } = applied.value);
    const next = rebaseBatch(mine, [remote], {
      rules: PAIR_RULES,
      splitLengths: [remote.splitLengths],
    });
    const at = history.at(index + 1);
    if (next.isErr() || at === undefined) return undefined;
    const placed = applyBatch(at, next.value.ops);
    if (placed.isErr()) return undefined;
    mine = {
      ...next.value,
      revision: remote.revision + 1,
      effects: placed.value.effects,
    };
  }
  return document;
};

/** Each paragraph's characters with their run formatting, however runs are cut. */
const formattedText = (document: Document) =>
  storyParagraphs(storyBody(document, MAIN)).map(({ paragraph: held }) =>
    held.content.flatMap((item) =>
      item.type === "run"
        ? item.content.flatMap((leaf) =>
            leaf.type === "text"
              ? Array.from(
                  leaf.text,
                  (character) =>
                    `${character}${JSON.stringify(item.formatting ?? {})}`,
                )
              : [],
          )
        : [],
    ),
  );

const textsOf = (document: Document): string[] =>
  storyParagraphs(storyBody(document, MAIN)).map(({ paragraph: held }) =>
    paragraphLogicalText(held),
  );

/** A paragraph's content with neighbouring runs of one formatting made one. */
const withRunsJoined = (
  content: readonly ParagraphContent[],
): ParagraphContent[] => {
  const joined: ParagraphContent[] = [];
  for (const item of content) {
    const last = joined.at(-1);
    if (item.type !== "run" || last?.type !== "run") {
      joined.push(
        item.type === "run"
          ? { ...item, content: withTextsJoined(item.content) }
          : item,
      );
      continue;
    }
    const { content: before, ...lastFields } = last;
    const { content: after, ...fields } = item;
    if (!equalForStaleness(lastFields, fields)) {
      joined.push({ ...item, content: withTextsJoined(after) });
      continue;
    }
    joined[joined.length - 1] = {
      ...last,
      content: withTextsJoined([...before, ...after]),
    };
  }
  return joined;
};

const withTextsJoined = (leaves: Run["content"]): Run["content"] => {
  const joined: Run["content"] = [];
  for (const leaf of leaves) {
    const last = joined.at(-1);
    if (leaf.type === "text" && last?.type === "text")
      joined[joined.length - 1] = { ...last, text: last.text + leaf.text };
    else joined.push(leaf);
  }
  return joined;
};

/** Everything a body holds but where its runs are cut. */
const withoutCuts = (document: Document) =>
  document.package.document.content.map((block) => {
    if (block.type !== "paragraph") return block;
    const { content, ...fields } = block;
    return { fields, content: withRunsJoined(content) };
  });

/**
 * One edit at every place of a paragraph: typing with a run of its own and
 * typing into the run beside it, a deletion, a format and a comment.
 */
const followUps = (document: Document): readonly DocumentOp[] => {
  const held = paragraphIn(document, SECOND);
  if (held === undefined) return [];
  const length = paragraphLength(held);
  const at = (offset: number): TextPosition => ({
    story: MAIN,
    blockId: SECOND,
    offset,
  });
  const edits: DocumentOp[] = [];
  for (let offset = 0; offset <= length; offset += 1) {
    const gap = { ...at(offset), zeroWidthBefore: 0 };
    edits.push(contentAt(gap, "n", false), {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: gap,
      text: "n",
      runProps: "inherit",
    });
    for (let end = offset + 1; end <= length; end += 1) {
      const range = { from: at(offset), to: at(end) };
      edits.push(
        { type: DOCUMENT_OP_TYPES.DELETE_RANGE, ...range },
        {
          type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
          ...range,
          patch: { italic: true },
        },
        {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: {
            id: 990,
            author: "Reviewer",
            content: [paragraph("20000001", [run(text("Note"))])],
          },
          anchor: { kind: "range", ...range },
        },
      );
    }
  }
  return edits;
};

/**
 * The same later edit leaves the same in both, wherever their runs are cut.
 * Returns how many applied.
 */
const expectSameFollowUps = (left: Document, right: Document): number => {
  let appliedEdits = 0;
  for (const edit of followUps(left)) {
    const [first, second] = [left, right].map((document) => {
      const applied = applyBatch(document, [edit]);
      return applied.isErr()
        ? applied.error.message
        : withoutCuts(applied.value.document);
    });
    expect(first).toEqual(second);
    if (typeof first !== "string") appliedEdits += 1;
  }
  return appliedEdits;
};

const bothOrders = (picked: Scenario) => {
  const replay = replayOf(picked);
  if (replay?.seamed === undefined) return undefined;
  const { base, insertion, sequenced, history, seamed } = replay;
  const first = insertionFirst(base, insertion, sequenced, history);
  return first === undefined
    ? undefined
    : { deletionFirst: seamed, typedFirst: first, replay };
};

/**
 * Whether the two orders first part at a direct deletion touching the typed
 * letter. The deletion leaves the letter beside text it was not typed beside:
 * sequenced after the deletion, its seam joins it there, and before it, the
 * runs stay as the deletion left them. Nothing else may cut runs otherwise.
 */
const partAtDeletionBesideTyping = (picked: Scenario): boolean => {
  if (!picked.typed || picked.together) return false;
  for (const [index, edit] of picked.tail.entries()) {
    const before = bothOrders({ ...picked, tail: picked.tail.slice(0, index) });
    const after = bothOrders({
      ...picked,
      tail: picked.tail.slice(0, index + 1),
    });
    if (before === undefined || after === undefined) return false;
    if (equalForStaleness(after.deletionFirst.document, after.typedFirst))
      continue;
    if (
      edit.kind !== "delete" ||
      !equalForStaleness(before.deletionFirst.document, before.typedFirst)
    )
      return false;
    const letter = before.deletionFirst.ops.at(0);
    const deletion = after.replay.sequenced.at(-1)?.ops.at(0);
    return (
      letter?.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
      deletion?.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
      letter.at.blockId === deletion.from.blockId &&
      letter.at.offset >= deletion.from.offset &&
      letter.at.offset <= deletion.to.offset
    );
  }
  return false;
};

type Reached = {
  accepted: number;
  seams: number;
  compared: number;
  leavesCompared: number;
  /** Cases a deletion of the seam leaves in differently cut runs. */
  cutApart: number;
  tails: Set<string>;
};
const nothing = (): Reached => ({
  accepted: 0,
  seams: 0,
  compared: 0,
  leavesCompared: 0,
  cutApart: 0,
  tails: new Set(),
});

/**
 * The insertion rebased over the join and the edits after it, as production
 * does (`seamed`) and without the seam (`plain`), each undefined when refused.
 * Undefined when the two paragraphs' records do not merge that deep.
 */
const replayOf = (picked: Scenario) => {
  const base = baseOf(picked);
  const join = applyBatch(base, [
    {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: MAIN,
      blockId: FIRST,
      nextBlockId: SECOND,
      depth: picked.depth,
    },
  ]);
  // Records that do not merge that deep are no such join.
  if (join.isErr()) return undefined;
  const steps: (readonly DocumentOp[])[] = [
    [
      {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: MAIN,
        blockId: FIRST,
        nextBlockId: SECOND,
        depth: picked.depth,
      },
    ],
  ];
  let { document } = join.value;
  const kinds: string[] = [];
  for (const [serial, edit] of picked.tail.entries()) {
    const ops = tailOps(document, edit, serial, join.value.inverse);
    if (ops === undefined) continue;
    const applied = applyBatch(document, ops);
    if (applied.isErr()) continue;
    ({ document } = applied.value);
    steps.push(ops);
    kinds.push(edit.kind);
  }
  const batches = picked.together ? [steps.flat()] : steps;
  const history = [base];
  const sequenced: MeasuredBatch[] = [];
  for (const [index, ops] of batches.entries()) {
    const applied = applyBatch(history.at(-1) ?? base, ops).unwrap();
    history.push(applied.document);
    sequenced.push({
      ...batchOf(`remote-${index}`, index, ops),
      revision: index + 1,
      effects: applied.effects,
      splitLengths: applied.splitLengths,
    });
  }
  const insertion = batchOf("insertion", 0, insertionOf(base, picked));
  const plain = rebasedOver(insertion, sequenced, document, WITHOUT_SEAM);
  const seamed = rebasedOver(insertion, sequenced, document, PAIR_RULES);
  // Whether a deletion after the join took the insertion's seam, edit by edit.
  let seamDeleted = false;
  let pending = insertion;
  let at = base;
  let hadSeam = false;
  for (const [index, ops] of steps.entries()) {
    const applied = applyBatch(at, ops).unwrap();
    at = applied.document;
    const moved = rebaseBatch(
      pending,
      [
        {
          ...batchOf(`step-${index}`, index, ops),
          revision: index + 1,
          effects: applied.effects,
        },
      ],
      { rules: PAIR_RULES, splitLengths: [applied.splitLengths] },
    );
    if (moved.isErr()) break;
    pending = moved.value;
    const hasSeam = pending.ops.some(isYieldingSeam);
    if (hadSeam && !hasSeam) seamDeleted = kinds.at(index - 1) === "delete";
    hadSeam = hasSeam;
  }
  return {
    base,
    insertion,
    sequenced,
    history,
    kinds,
    plain,
    seamed,
    seamDeleted,
  };
};

const law = (reached: Reached = nothing()) =>
  fc.property(scenario, (picked) => {
    const replay = replayOf(picked);
    if (replay === undefined) return;
    const {
      base,
      insertion,
      sequenced,
      history,
      kinds,
      plain,
      seamed,
      seamDeleted,
    } = replay;
    // The seam costs the insertion nothing: it is accepted as without one.
    expect(seamed === undefined).toBe(plain === undefined);
    if (seamed === undefined) return;
    reached.accepted += 1;
    if (seamed.ops.some(isYieldingSeam)) reached.seams += 1;
    for (const kind of kinds) reached.tails.add(kind);
    if (kinds.includes("trackedDelete")) return;
    const other = insertionFirst(base, insertion, sequenced, history);
    if (other === undefined) return;
    reached.compared += 1;
    if (picked.firstEdge !== "none" || picked.secondEdge !== "none")
      reached.leavesCompared += 1;
    // Whatever else the orders leave, they leave the same formatted text.
    expect(formattedText(seamed.document)).toEqual(formattedText(other));
    if (equalForStaleness(seamed.document, other)) return;
    // A deletion that takes content across the seam takes the seam as well.
    // Where it left a part of the run there, the insertion-first order still
    // has that part in the insertion's run, so only the cut differs.
    if (seamDeleted) {
      reached.cutApart += 1;
      return;
    }
    // Three pairs leave different runs without any paragraph join too: a
    // deletion or a format reaching zero-width leaves at the insertion, and a
    // format beside typing that joins its run to alike neighbours. There the
    // seam must not part two orders that meet without it.
    const leaves = picked.firstEdge !== "none" || picked.secondEdge !== "none";
    const partsWithoutJoin =
      (kinds.includes("delete") && leaves) ||
      (kinds.includes("format") && (leaves || picked.typed));
    if (
      partsWithoutJoin &&
      (plain === undefined || !equalForStaleness(plain.document, other))
    )
      return;
    if (partAtDeletionBesideTyping(picked)) {
      expect(withoutCuts(seamed.document)).toEqual(withoutCuts(other));
      expectSameFollowUps(seamed.document, other);
      return;
    }
    expect(seamed.document.package.document.content).toEqual(
      other.package.document.content,
    );
    throw new Error("The two orders leave different documents.");
  });

const NUM_RUNS = 2000;

describe("an insertion beside a paragraph join that merges records", () => {
  test(
    "is accepted as without its seam, and leaves the same runs in either order",
    async () => {
      await assertProperty(law(), {
        id: "insertion beside a record join and its tail",
        numRuns: NUM_RUNS,
      });
      const reached = nothing();
      await checkCoverageSample(law(reached), NUM_RUNS);
      expect(reached.accepted).toBeGreaterThan(100);
      expect(reached.seams).toBeGreaterThan(30);
      expect(reached.leavesCompared).toBeGreaterThan(30);
      expect(reached.cutApart).toBeGreaterThan(0);
      expect([...reached.tails].toSorted()).toEqual([...TAIL_KINDS].toSorted());
    },
    propertyTestTimeout(60_000),
  );

  const example = (
    picked: Pick<Scenario, "half" | "distance" | "leaf"> & Partial<Scenario>,
  ): Scenario => ({
    first: "a",
    firstEdge: "none",
    second: "b",
    secondEdge: "none",
    depth: 1,
    bold: false,
    typed: false,
    tail: [],
    together: false,
    ...picked,
  });

  /** The seams the insertion carries in the end; undefined when refused. */
  const seamsOf = (picked: Scenario): number | undefined =>
    replayOf(picked)?.seamed?.ops.filter(isYieldingSeam).length;
  const FIRST_END = { half: "first", distance: 0, leaf: 0 } as const;

  test("takes its seam only past the leaves ending the first paragraph", () => {
    const breakAtEnd = { firstEdge: "breakInOwnRun" } as const;
    expect(seamsOf(example({ ...FIRST_END, ...breakAtEnd }))).toBe(0);
    expect(seamsOf(example({ ...FIRST_END, ...breakAtEnd, leaf: 1 }))).toBe(1);
    expect(seamsOf(example(FIRST_END))).toBe(1);
    expect(seamsOf(example({ ...FIRST_END, half: "second" }))).toBe(1);
  });

  test.each([true, false])(
    "is accepted over a deletion after the join (one batch: %p)",
    (together) => {
      const tail = [{ kind: "delete" as const, at: 1, width: 1 }];
      const over = { ...FIRST_END, together, tail };
      // The deletion takes the whole run across the boundary, and the seam.
      expect(seamsOf(example(over))).toBe(0);
      // Taking a part of the run beside the seam takes the seam too.
      expect(seamsOf(example({ ...over, second: "bd" }))).toBe(0);
      // Past the text beside the seam, a deletion leaves it.
      const beyond = [{ kind: "delete" as const, at: 2, width: 1 }];
      expect(seamsOf(example({ ...over, second: "bd", tail: beyond }))).toBe(1);
      // The seam typing brings along goes too, and the typed text stands.
      const typed = replayOf(example({ ...over, typed: true }));
      expect(typed?.seamed?.document).toBeDefined();
      if (typed?.seamed === undefined) return;
      const typedFirst = insertionFirst(
        typed.base,
        typed.insertion,
        typed.sequenced,
        typed.history,
      );
      expect(textsOf(typed.seamed.document)).toEqual(["ax", "next"]);
      // One batch joining and deleting refuses over typing sequenced first.
      expect(typedFirst && textsOf(typedFirst)).toEqual(
        together ? undefined : ["ax", "next"],
      );
      expect(typed.seamed.ops.some(isYieldingSeam)).toBe(false);
    },
  );

  test("leaves other cuts, and nothing else, beside a deletion", () => {
    const orders = bothOrders(
      example({
        ...FIRST_END,
        distance: 1,
        typed: true,
        tail: [{ kind: "delete", at: 0, width: 1 }],
      }),
    );
    expect(orders).toBeDefined();
    if (orders === undefined) return;
    const { deletionFirst, typedFirst } = orders;
    const contentOf = (document: Document) =>
      paragraphIn(document, SECOND)?.content;
    expect(contentOf(deletionFirst.document)).toEqual([run(text("xb"))]);
    expect(contentOf(typedFirst)).toEqual([run(text("x"), text("b"))]);
    expect(withoutCuts(deletionFirst.document)).toEqual(
      withoutCuts(typedFirst),
    );
    // Three places for each typing, three ranges for each other edit.
    expect(expectSameFollowUps(deletionFirst.document, typedFirst)).toBe(15);
  });

  const EMPTIED = [
    { kind: "delete", at: 0, width: 2 },
    { kind: "split", at: 0, width: 1 },
  ] as const;

  test.each([
    ["", { distance: 1, tail: [...EMPTIED] }, ["x", "", "next"]],
    [
      " and typed into",
      {
        distance: 0,
        tail: [...EMPTIED, { kind: "insert" as const, at: 0, width: 1 }],
      },
      ["yx", "", "next"],
    ],
  ])(
    "keeps its paragraph when that is emptied, split%s",
    (_, picked, texts) => {
      const replay = replayOf(example({ ...FIRST_END, ...picked }));
      const other =
        replay &&
        insertionFirst(
          replay.base,
          replay.insertion,
          replay.sequenced,
          replay.history,
        );
      expect(replay?.seamed && textsOf(replay.seamed.document)).toEqual(texts);
      expect(replay?.seamed?.document).toEqual(other);
    },
  );

  test("is refused in either order beside text inheriting its run", () => {
    const tail = [...EMPTIED, { kind: "insertText" as const, at: 0, width: 1 }];
    const replay = replayOf(example({ ...FIRST_END, tail }));
    expect(replay).toBeDefined();
    if (replay === undefined) return;
    const { base, insertion, sequenced, history } = replay;
    expect(replay.seamed).toBeUndefined();
    expect(insertionFirst(base, insertion, sequenced, history)).toBeUndefined();
  });
});
