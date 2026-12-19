/**
 * A save and reload changes no comment's fate. A load gives each comment the
 * kind its markers' coverage implies (`loadedAnchorKinds`); a tracked
 * replacement accepted, then a direct deletion of its words, keeps and
 * retires the same comments whether the document was reloaded between those
 * steps or not. Rejecting everything keeps the comments rejecting the
 * document's own pending changes keeps, through a save and reload after it. Range markers stand between words or inside
 * another author's pending change.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import { checkCoverageSample } from "../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  ParagraphContent,
  TrackedChangeInfo,
  TrackedRunContent,
} from "../../model/document";
import { applyDocumentOps } from "../apply";
import { loadedAnchorKinds, survivingComments } from "../comments";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import { leafSpans } from "../leaves";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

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

/** `document` with its comments as a load labels them (`loadedAnchorKinds`). */
const asLoaded = (document: Document): Document => {
  const { comments } = document.package.document;
  if (comments === undefined) return document;
  const kinds = loadedAnchorKinds(document);
  const loaded = [];
  for (const comment of comments) {
    const anchorKind = kinds.get(comment.id);
    loaded.push(
      anchorKind === undefined ? comment : { ...comment, anchorKind },
    );
  }
  return {
    ...document,
    package: {
      ...document.package,
      document: { ...document.package.document, comments: loaded },
    },
  };
};

/** `document` saved, which keeps the surviving comments, and opened again. */
const reload = (document: Document): Document =>
  asLoaded({
    ...document,
    package: {
      ...document.package,
      document: {
        ...document.package.document,
        comments: survivingComments(document),
      },
    },
  });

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
  const ids = allocateEditorIntentIds(document, intent);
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

/** Where the words replacing the stretch stand, once accepted. */
const wordsAt = (document: Document): { from: Gap; to: Gap } => {
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph") continue;
    for (const { node, before } of leafSpans(block.content)) {
      if (node.type !== "text") continue;
      const index = node.text.indexOf(TEXT);
      if (index === -1) continue;
      const blockId = block.paraId ?? "";
      const offset = before.offset + index;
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
    for (const { node, ancestors } of leafSpans(block.content)) {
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
  fc.property(caseArbitrary, (drawn) => {
    const opened = asLoaded(build(drawn));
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
        for (const { node, ancestors } of leafSpans(block.content))
          if (
            (node.type === "commentRangeStart" ||
              node.type === "commentRangeEnd") &&
            ancestors.length > 0
          )
            tally.add(`${node.type}InChange`);
    const pending = replace(opened, { from, to, text: TEXT }, true);
    const kinds = loadedAnchorKinds(opened);
    if ([...holdingInsertion(pending)].some((id) => kinds.get(id) === "point"))
      tally.add("intoEmpty");
    // Rejected, it keeps the comments rejecting the document's own pending
    // changes keeps, through a save and reload after it too.
    const rejected = resolveAll(pending, REVISION_DECISIONS.REJECT);
    const restored = commentIds(resolveAll(opened, REVISION_DECISIONS.REJECT));
    expect([commentIds(rejected), commentIds(reload(rejected))]).toEqual([
      restored,
      restored,
    ]);
    // Accepted, then the words deleted directly: the same comments stay with
    // a reload after the edit, after the acceptance, or none.
    const accepted = resolveAll(pending, REVISION_DECISIONS.ACCEPT);
    const outcomeOf = (document: Document) => {
      const deleted = replace(
        document,
        { ...wordsAt(document), text: "" },
        false,
      );
      return {
        accepted: commentIds(document),
        deleted: commentIds(deleted),
        reloaded: commentIds(reload(deleted)),
      };
    };
    const expected = outcomeOf(accepted);
    for (const document of [
      resolveAll(reload(pending), REVISION_DECISIONS.ACCEPT),
      reload(accepted),
    ])
      expect(outcomeOf(document)).toEqual(expected);
    if (expected.deleted.length < expected.accepted.length)
      tally.add("retiredByDeletion");
  });

test(
  "a save and reload around a tracked replacement and its resolution keeps and retires the same comments",
  () => {
    assertProperty(law(new Set()), {
      id: "comment retirement across reload",
      numRuns: 200,
    });
    const tally: Tally = new Set();
    checkCoverageSample(law(tally), COVERAGE_RUNS);
    expect([...tally].toSorted()).toEqual([
      "commentRangeEndInChange",
      "commentRangeStartInChange",
      "intoEmpty",
      "retiredByDeletion",
    ]);
  },
  propertyTestTimeout(60_000),
);

test("a tracked replacement of a range's last standing words, which ends inside the author's deletion, retires it once accepted as the direct edit does", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: paraId(0),
            content: [
              { type: "commentRangeStart", id: 1 },
              run("ab"),
              {
                type: "deletion",
                info: { id: 10, author: "A", date: DATE },
                content: [run("old"), { type: "commentRangeEnd", id: 1 }],
              },
              run("cd"),
              { type: "commentReference", id: 1 },
            ],
          },
        ],
        comments: [
          {
            id: 1,
            author: "R",
            date: DATE,
            content: [
              { type: "paragraph", paraId: "0A000001", content: [run("N")] },
            ],
          },
        ],
      },
    },
  };
  const words = (offset: number) => ({
    from: { blockId: paraId(0), offset, zeroWidthBefore: 0 },
    to: { blockId: paraId(0), offset: offset + 2, zeroWidthBefore: 0 },
    text: TEXT,
  });
  const tracked = resolveAll(
    replace(document, words(0), true),
    REVISION_DECISIONS.ACCEPT,
  );
  const direct = replace(
    resolveAll(document, REVISION_DECISIONS.ACCEPT),
    words(0),
    false,
  );
  expect(commentIds(tracked)).toEqual(commentIds(direct));
});
