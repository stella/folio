/**
 * A save and reload changes no comment's fate. A load gives each comment the
 * kind its markers' coverage implies; a tracked
 * replacement accepted, then a direct deletion of its words, keeps and
 * retires the same comments whether the document was reloaded between those
 * steps or not. Rejecting everything keeps the comments rejecting the
 * document's own pending changes keeps, through a save and reload after it. Range markers stand between words or inside
 * another author's pending change.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  applyDocumentOps,
  compileEditorIntent,
  createEditorIntentIdAllocator,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "@stll/docx-core/ops";

import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type {
  Document,
  ParagraphContent,
  RunContent,
  TrackedChangeInfo,
  TrackedRunContent,
} from "../types/document";
import { parseDocx } from "./parser";
import { createDocx } from "./rezip";

const DATE = "2026-01-01T00:00:00Z";
const COVERAGE_RUNS = 400;
const WORDS = ["ab", "cd", "xy", "z"] as const;
const TEXT = "new";

/** A boundary between the words of a paragraph, past `past` of its markers. */
type Point = { paragraph: number; at: number; past: number };
type Bound = { paragraph: number; at: number };
/** Another author's pending change around a word, or none. */
const WRAPS = ["none", "insertion", "deletion", "moveTo", "moveFrom"] as const;
type Wrap = (typeof WRAPS)[number];
/**
 * Where the markers at a boundary stand: between the words, or inside the
 * change around the word before or after it, when that word has one.
 */
const PLACES = ["between", "previous", "next"] as const;
type Place = (typeof PLACES)[number];
type Case = {
  paragraphs: string[][];
  /** Per paragraph and word. */
  wraps: Wrap[][];
  /** Per paragraph and boundary, one more than its words. */
  places: Place[][];
  ranges: { start: Bound; end: Bound }[];
  from: Point;
  to: Point;
};
type Tally = Set<string>;

const compare = (left: Bound, right: Bound) =>
  left.paragraph - right.paragraph || left.at - right.at;

const paraId = (index: number) => `1000000${String(index)}`;

const run = (text: string): TrackedRunContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

/** The markers at a boundary: ends of earlier ranges, openings, then ends of empty ones. */
const markersAt = (ranges: Case["ranges"], at: Bound): TrackedRunContent[] => [
  ...ranges.flatMap(({ start, end }, id): TrackedRunContent[] =>
    compare(end, at) === 0 && compare(start, at) < 0
      ? [{ type: "commentRangeEnd", id }]
      : [],
  ),
  ...ranges.flatMap(({ start }, id): TrackedRunContent[] =>
    compare(start, at) === 0 ? [{ type: "commentRangeStart", id }] : [],
  ),
  ...ranges.flatMap(({ start, end }, id): TrackedRunContent[] =>
    compare(end, at) === 0 && compare(start, at) === 0
      ? [{ type: "commentRangeEnd", id }]
      : [],
  ),
];

const wrapped = (
  wrap: Exclude<Wrap, "none">,
  info: TrackedChangeInfo,
  content: TrackedRunContent[],
): ParagraphContent => {
  switch (wrap) {
    case "insertion":
      return { type: "insertion", info, content };
    case "deletion":
      return { type: "deletion", info, content };
    case "moveTo":
      return { type: "moveTo", info, content };
    case "moveFrom":
      return { type: "moveFrom", info, content };
    default:
      wrap satisfies never;
      throw new TypeError("Unknown change");
  }
};

/** A paragraph's words, each in its change, with the markers at each boundary. */
const paragraphContent = (
  { ranges, wraps, places }: Case,
  words: readonly string[],
  paragraph: number,
): ParagraphContent[] => {
  const wrapOf = (at: number) => wraps[paragraph]?.[at] ?? "none";
  const placeOf = (at: number) => places[paragraph]?.[at] ?? "between";
  const pieces = words.map((word): TrackedRunContent[] => [run(word)]);
  const between: TrackedRunContent[][] = words.map(() => []);
  between.push([]);
  for (let at = 0; at <= words.length; at += 1) {
    const markers = markersAt(ranges, { paragraph, at });
    const place = placeOf(at);
    if (place === "previous" && at > 0 && wrapOf(at - 1) !== "none")
      pieces[at - 1]?.push(...markers);
    else if (place === "next" && at < words.length && wrapOf(at) !== "none")
      pieces[at]?.unshift(...markers);
    else between[at]?.push(...markers);
  }
  const content: ParagraphContent[] = [];
  for (const [at, piece] of pieces.entries()) {
    content.push(...(between[at] ?? []));
    const wrap = wrapOf(at);
    const info = { id: 100 + paragraph * 10 + at, author: "B", date: DATE };
    if (wrap === "none") content.push(...piece);
    else content.push(wrapped(wrap, info, piece));
  }
  content.push(...(between[words.length] ?? []));
  return content;
};

const build = (drawn: Case): Document => ({
  package: {
    document: {
      content: drawn.paragraphs.map((words, paragraph) => ({
        type: "paragraph",
        paraId: paraId(paragraph),
        content: [
          ...paragraphContent(drawn, words, paragraph),
          ...(paragraph === drawn.paragraphs.length - 1
            ? drawn.ranges.map((_, id): ParagraphContent => ({
                type: "commentReference",
                id,
              }))
            : []),
        ],
      })),
      comments: drawn.ranges.map((_, id) => ({
        id,
        author: "R",
        date: DATE,
        anchorKind: "range" as const,
        content: [
          {
            type: "paragraph" as const,
            paraId: `0A0000${String(id).padStart(2, "0")}`,
            content: [run("Note.")],
          },
        ],
      })),
    },
  },
});

/** `document` saved and opened again. */
const reload = async (document: Document): Promise<Document> =>
  parseDocx(await createDocx(document), { preloadFonts: false });

const commentIds = (document: Document) =>
  (document.package.document.comments ?? [])
    .map(({ id }) => id)
    .toSorted((left, right) => left - right);

const resolveAll = (document: Document, decision: RevisionDecision) =>
  applyDocumentOps(document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: document.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content.flatMap((node) =>
              node.type === "insertion" ||
              node.type === "deletion" ||
              node.type === "moveTo" ||
              node.type === "moveFrom"
                ? [node.info.id]
                : [],
            )
          : [],
      ),
      decision,
    },
  ]).unwrap().document;

type Gap = { blockId: string; offset: number; zeroWidthBefore: number };

const replace = (
  document: Document,
  { from, to, text }: { from: Gap; to: Gap; text: string },
  tracked: boolean,
): Document => {
  const intent = {
    type: "replaceText" as const,
    from: { story: OP_STORIES.MAIN, ...from },
    to: { story: OP_STORIES.MAIN, ...to },
    text,
  };
  const ids = createEditorIntentIdAllocator()(document, intent).unwrap();
  const { ops } = compileEditorIntent(document, {
    intent,
    mode: tracked
      ? {
          type: "suggesting",
          revision: { id: ids.revisionId, author: "A", date: DATE },
          newIds: ids.newIds,
        }
      : { type: "editing", newIds: ids.newIds },
  }).unwrap();
  return applyDocumentOps(document, ops).unwrap().document;
};

type Leaf = {
  node: ParagraphContent | TrackedRunContent | RunContent;
  ancestors: readonly ParagraphContent[];
  offset: number;
};

/** The leaves of the records this file builds, with the text offset before each. */
const leavesOf = (content: readonly ParagraphContent[]): Leaf[] => {
  const leaves: Leaf[] = [];
  let offset = 0;
  const walk = (
    nodes: readonly (ParagraphContent | TrackedRunContent | RunContent)[],
    ancestors: readonly ParagraphContent[],
  ): void => {
    for (const node of nodes)
      switch (node.type) {
        case "run":
          walk(node.content, ancestors);
          break;
        case "insertion":
        case "deletion":
        case "moveFrom":
        case "moveTo":
          walk(node.content, [...ancestors, node]);
          break;
        default:
          leaves.push({ node, ancestors, offset });
          if (node.type === "text") offset += node.text.length;
      }
  };
  walk(content, []);
  return leaves;
};

/** Where the words replacing the stretch stand, once accepted. */
const wordsAt = (document: Document): { from: Gap; to: Gap } => {
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph") continue;
    for (const { node, offset: before } of leavesOf(block.content)) {
      if (node.type !== "text") continue;
      const index = node.text.indexOf(TEXT);
      if (index === -1) continue;
      const blockId = block.paraId ?? "";
      const offset = before + index;
      return {
        from: { blockId, offset, zeroWidthBefore: 0 },
        to: { blockId, offset: offset + TEXT.length, zeroWidthBefore: 0 },
      };
    }
  }
  throw new TypeError("The accepted words are missing");
};

/** Comments whose range holds the pending words. */
const holdingInsertion = (document: Document): Set<number> => {
  const holding = new Set<number>();
  const open = new Set<number>();
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph") continue;
    for (const { node, ancestors } of leavesOf(block.content)) {
      if (node.type === "commentRangeStart") open.add(node.id);
      if (node.type === "commentRangeEnd") open.delete(node.id);
      if (
        node.type === "text" &&
        ancestors.some(({ type }) => type === "insertion")
      )
        for (const id of open) holding.add(id);
    }
  }
  return holding;
};

const boundArbitrary = (paragraphs: string[][]) =>
  fc.nat({ max: paragraphs.length - 1 }).chain((paragraph) =>
    fc.record({
      paragraph: fc.constant(paragraph),
      at: fc.nat({ max: paragraphs[paragraph]?.length ?? 0 }),
    }),
  );

const caseArbitrary: fc.Arbitrary<Case> = fc
  .array(fc.array(fc.constantFrom(...WORDS), { minLength: 1, maxLength: 3 }), {
    minLength: 1,
    maxLength: 3,
  })
  .chain((paragraphs) => {
    const bound = boundArbitrary(paragraphs);
    const point = fc.record({
      paragraph: fc.constant(0),
      at: fc.constant(0),
      past: fc.nat({ max: 4 }),
    });
    return fc.record({
      paragraphs: fc.constant(paragraphs),
      wraps: fc.tuple(
        ...paragraphs.map((words) =>
          fc.array(fc.constantFrom(...WRAPS), {
            minLength: words.length,
            maxLength: words.length,
          }),
        ),
      ),
      places: fc.tuple(
        ...paragraphs.map((words) =>
          fc.array(fc.constantFrom(...PLACES), {
            minLength: words.length + 1,
            maxLength: words.length + 1,
          }),
        ),
      ),
      ranges: fc.array(
        fc.tuple(bound, bound, fc.boolean()).map(([left, right, empty]) => {
          const [start, end] =
            compare(left, right) <= 0 ? [left, right] : [right, left];
          return { start, end: empty ? start : end };
        }),
        { minLength: 1, maxLength: 3 },
      ),
      ends: fc.tuple(
        fc.tuple(bound, point),
        fc.tuple(bound, point),
        fc.boolean(),
      ),
    });
  })
  .map(
    ({
      paragraphs,
      wraps,
      places,
      ranges,
      ends: [[left, l], [right, r], collapsed],
    }) => {
      const sorted =
        compare(left, right) <= 0
          ? [
              { ...left, past: l.past },
              { ...right, past: r.past },
            ]
          : [
              { ...right, past: r.past },
              { ...left, past: l.past },
            ];
      const [from, to] = sorted;
      if (from === undefined || to === undefined)
        throw new TypeError("Two ends");
      return {
        paragraphs,
        wraps,
        places,
        ranges,
        from,
        to: collapsed ? from : to,
      };
    },
  );

/** The gap at a point: past `past` markers there, at most all of them. */
const gapOf = (drawn: Case, { paragraph, at, past }: Point): Gap => {
  const words = drawn.paragraphs[paragraph] ?? [];
  const markers = markersAt(drawn.ranges, { paragraph, at }).length;
  return {
    blockId: paraId(paragraph),
    offset: words.slice(0, at).join("").length,
    zeroWidthBefore: Math.min(past, markers),
  };
};

const law = (tally: Tally) =>
  fc.asyncProperty(caseArbitrary, async (drawn) => {
    const opened = await reload(build(drawn));
    const from = gapOf(drawn, drawn.from);
    const end = gapOf(drawn, drawn.to);
    // An end at the start's boundary stands past at least its markers.
    const to =
      end.blockId === from.blockId && end.offset === from.offset
        ? {
            ...end,
            zeroWidthBefore: Math.max(
              end.zeroWidthBefore,
              from.zeroWidthBefore,
            ),
          }
        : end;
    for (const block of opened.package.document.content)
      if (block.type === "paragraph")
        for (const { node, ancestors } of leavesOf(block.content))
          if (
            (node.type === "commentRangeStart" ||
              node.type === "commentRangeEnd") &&
            ancestors.length > 0
          )
            tally.add(`${node.type}InChange`);
    const pending = replace(opened, { from, to, text: TEXT }, true);
    const points = new Set(
      (opened.package.document.comments ?? []).flatMap(({ id, anchorKind }) =>
        anchorKind === "point" ? [id] : [],
      ),
    );
    if ([...holdingInsertion(pending)].some((id) => points.has(id)))
      tally.add("intoEmpty");
    // Rejected, it keeps the comments rejecting the document's own pending
    // changes keeps, through a save and reload after it too.
    const rejected = resolveAll(pending, REVISION_DECISIONS.REJECT);
    const restored = commentIds(resolveAll(opened, REVISION_DECISIONS.REJECT));
    expect([commentIds(rejected), commentIds(await reload(rejected))]).toEqual([
      restored,
      restored,
    ]);
    expect(
      commentIds(resolveAll(await reload(pending), REVISION_DECISIONS.REJECT)),
    ).toEqual(restored);
    // Accepted, then the words deleted directly: the same comments stay with
    // a reload after the edit, after the acceptance, or none.
    const accepted = resolveAll(pending, REVISION_DECISIONS.ACCEPT);
    const outcomeOf = async (document: Document) => {
      const deleted = replace(
        document,
        { ...wordsAt(document), text: "" },
        false,
      );
      return {
        accepted: commentIds(document),
        deleted: commentIds(deleted),
        reloaded: commentIds(await reload(deleted)),
      };
    };
    const expected = await outcomeOf(accepted);
    for (const document of [
      resolveAll(await reload(pending), REVISION_DECISIONS.ACCEPT),
      await reload(accepted),
    ])
      expect(await outcomeOf(document)).toEqual(expected);
    if (expected.deleted.length < expected.accepted.length)
      tally.add("retiredByDeletion");
  });

test(
  "a save and reload around a tracked replacement and its resolution keeps and retires the same comments",
  async () => {
    await assertProperty(law(new Set()), {
      id: "comment retirement across reload",
      numRuns: 200,
    });
    const tally: Tally = new Set();
    await checkCoverageSample(law(tally), COVERAGE_RUNS);
    expect([...tally].toSorted()).toEqual([
      "commentRangeEndInChange",
      "commentRangeStartInChange",
      "intoEmpty",
      "retiredByDeletion",
    ]);
  },
  propertyTestTimeout(180_000),
);
