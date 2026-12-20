/**
 * A replacement keeps a comment whose range holds other content than the
 * replaced words, or opens among them and ends past them, and retires one
 * opening before them that holds nothing else: the rule `rangeEndAfterDeletion`
 * states. That holds directly and once a tracked replacement is accepted,
 * over ranges across paragraphs, words struck in any paragraph by either
 * author, and whole-paragraph replacements.
 *
 * A tracked edit is compared with the same edit made directly on the document
 * its author sees: the one their own earlier deletions leave once accepted.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";
import assert from "node:assert/strict";

import { checkCoverageSample } from "../../../../../test/property-coverage";
import {
  assertKnownProperty,
  assertProperty,
  type KnownPropertyFailure,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import { type LeafSpan, leafSpans, zeroWidthLeavesAt } from "../leaves";
import { contentWidth } from "../offsets";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";
import { withClassifiedAnchors } from "./replacementAnchorKinds";

const DATE = "2026-01-01T00:00:00Z";
const COVERAGE_RUNS = 1000;
const AUTHORS = ["A", "B"] as const;

type Segment = { text: string; struck?: (typeof AUTHORS)[number] };
/** A gap between two segments of a paragraph, or at either end. */
type Boundary = { paragraph: number; at: number };
type Case = {
  paragraphs: Segment[][];
  /**
   * A comment's reference follows its range's end, or, `last`, stands at the
   * end of the last paragraph, so the range's own paragraph can be replaced
   * whole.
   */
  ranges: { start: Boundary; end: Boundary; reference?: "last" }[];
  /**
   * Boundaries of the paragraph, and characters into the segment after each,
   * so the replacement can start or end inside a struck segment.
   */
  replaced: {
    paragraph: number;
    from: number;
    to: number;
    fromCut: number;
    toCut: number;
    /** The stretch starts past the markers at `from`, not before them. */
    fromSide?: "pastMarkers";
  };
  author: (typeof AUTHORS)[number] | "C";
  /** Bookmarks standing before the comment markers at these boundaries. */
  blockers?: Boundary[];
};

const compare = (left: Boundary, right: Boundary) =>
  left.paragraph - right.paragraph || left.at - right.at;

const paraId = (index: number) => `1000000${index}`;

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

/**
 * Each paragraph's content, with the content before each of its boundaries
 * and before the segment after each.
 */
const build = ({ paragraphs, ranges, blockers = [] }: Case) => {
  let revision = 100;
  const before: ParagraphContent[][][] = [];
  const segmentStarts: ParagraphContent[][][] = [];
  const document: Document = {
    package: {
      document: {
        content: paragraphs.map((segments, paragraph) => {
          const content: ParagraphContent[] = [];
          const prefixes: ParagraphContent[][] = [];
          const starts: ParagraphContent[][] = [];
          for (let at = 0; at <= segments.length; at++) {
            const here = { paragraph, at };
            prefixes.push([...content]);
            for (const [index, blocker] of blockers.entries())
              if (compare(blocker, here) === 0)
                content.push(
                  {
                    type: "bookmarkStart",
                    id: 900 + index,
                    name: `_Ref${String(index)}`,
                  },
                  { type: "bookmarkEnd", id: 900 + index },
                );
            // Markers sharing a boundary stand in the order the ranges were
            // drawn, so ranges there cross as well as nest.
            for (const [id, { start, end, reference }] of ranges.entries()) {
              if (compare(end, here) === 0)
                content.push({ type: "commentRangeEnd", id });
              if (compare(end, here) === 0 && reference === undefined)
                content.push({ type: "commentReference", id });
              if (compare(start, here) === 0)
                content.push({ type: "commentRangeStart", id });
            }
            starts.push([...content]);
            const segment = segments[at];
            if (segment === undefined) continue;
            content.push(
              segment.struck === undefined
                ? run(segment.text)
                : {
                    type: "deletion",
                    info: {
                      id: revision++,
                      author: segment.struck,
                      date: DATE,
                    },
                    content: [run(segment.text)],
                  },
            );
          }
          if (paragraph === paragraphs.length - 1)
            for (const [id, { reference }] of ranges.entries())
              if (reference === "last")
                content.push({ type: "commentReference", id });
          before.push(prefixes);
          segmentStarts.push(starts);
          return { type: "paragraph", paraId: paraId(paragraph), content };
        }),
        comments: ranges.map((_, id) => ({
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
  };
  return { document, before, segmentStarts };
};

/** The ids of the revisions `author` made. */
const revisionsBy = (document: Document, author: string): number[] => {
  const found = new Set<number>();
  const walk = (value: unknown): void => {
    if (Array.isArray(value)) {
      for (const item of value) walk(item);
      return;
    }
    if (typeof value !== "object" || value === null) return;
    if (
      "info" in value &&
      typeof value.info === "object" &&
      value.info !== null &&
      "id" in value.info &&
      typeof value.info.id === "number" &&
      "author" in value.info &&
      value.info.author === author
    )
      found.add(value.info.id);
    for (const item of Object.values(value)) walk(item);
  };
  walk(document.package.document.content);
  return [...found];
};

const resolve = (
  document: Document,
  revisionIds: readonly number[],
  decision: RevisionDecision,
) =>
  revisionIds.length === 0
    ? document
    : applyDocumentOps(document, [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds,
          decision,
        },
      ]).unwrap().document;
const accept = (document: Document, revisionIds: readonly number[]) =>
  resolve(document, revisionIds, REVISION_DECISIONS.ACCEPT);

/**
 * Each paragraph's text and markers, with the records around them; text
 * under the same records reads as one piece, whatever runs split it.
 */
const layoutOf = (document: Document, textOnly = false): string[] =>
  document.package.document.content.map((block) => {
    if (block.type !== "paragraph") return block.type;
    const pieces: { records: string; leaf: string; text: boolean }[] = [];
    for (const { node, ancestors } of leafSpans(block.content)) {
      if (textOnly && node.type !== "text") continue;
      const records = ancestors
        .flatMap((record) =>
          record.type === "deletion" || record.type === "insertion"
            ? [`${record.type}:${record.info.author}`]
            : [],
        )
        .join("/");
      const last = pieces.at(-1);
      if (node.type === "text" && last?.text && last.records === records) {
        last.leaf += node.text;
        continue;
      }
      pieces.push({
        records,
        leaf:
          node.type === "text"
            ? node.text
            : `${node.type}${"id" in node ? `:${node.id}` : ""}`,
        text: node.type === "text",
      });
    }
    return pieces
      .map(({ records, leaf }) =>
        records === "" ? leaf : `${records}(${leaf})`,
      )
      .join("|");
  });

const commentIds = (document: Document): number[] =>
  (document.package.document.comments ?? []).map(({ id }) => id);

/** A gap: characters, then markers past them. */
type At = { offset: number; zeroWidthBefore: number };
const atOffset = (offset: number): At => ({ offset, zeroWidthBefore: 0 });

type ReplaceOptions = {
  document: Document;
  blockId: string;
  /** The paragraph `to` is in, when not `blockId`. */
  toBlockId?: string;
  from: At;
  to: At;
  author?: string | undefined;
  suggestionId?: string | undefined;
};
const replace = ({
  document,
  blockId,
  toBlockId = blockId,
  from,
  to,
  author,
  suggestionId,
}: ReplaceOptions): Document => {
  const intent = {
    type: "replaceText" as const,
    from: { story: OP_STORIES.MAIN, blockId, ...from },
    to: { story: OP_STORIES.MAIN, blockId: toBlockId, ...to },
    text: "new",
  };
  const ids = allocateEditorIntentIds(document, intent);
  const { ops } = compileEditorIntent(document, {
    intent,
    mode:
      author === undefined
        ? { type: "editing", newIds: ids.newIds }
        : {
            type: "suggesting",
            revision: {
              id: ids.revisionId,
              author,
              date: DATE,
              ...(suggestionId === undefined ? {} : { suggestionId }),
            },
            newIds: ids.newIds,
          },
  }).unwrap();
  return applyDocumentOps(document, ops).unwrap().document;
};

const segment = fc.record(
  {
    text: fc.constantFrom("ab", "cde", "f"),
    struck: fc.constantFrom(...AUTHORS),
  },
  { requiredKeys: ["text"] },
);

const caseArbitrary: fc.Arbitrary<Case> = fc
  .array(fc.array(segment, { minLength: 1, maxLength: 3 }), {
    minLength: 2,
    maxLength: 3,
  })
  .chain((paragraphs) => {
    const boundary = fc
      .nat({ max: paragraphs.length - 1 })
      .chain((paragraph) =>
        fc
          .nat({ max: paragraphs[paragraph]?.length ?? 0 })
          .map((at) => ({ paragraph, at })),
      );
    const replaced = fc
      .nat({ max: paragraphs.length - 1 })
      .chain((paragraph) => {
        const length = paragraphs[paragraph]?.length ?? 0;
        return fc.oneof(
          // The whole paragraph.
          fc.constant({ paragraph, from: 0, to: length }),
          fc
            .tuple(fc.nat({ max: length }), fc.nat({ max: length }))
            .map(([left, right]) => ({
              paragraph,
              from: Math.min(left, right),
              to: Math.max(left, right),
            })),
        );
      });
    const cut = fc.nat({ max: 2 });
    return fc.record({
      paragraphs: fc.constant(paragraphs),
      ranges: fc.array(
        fc
          .tuple(
            fc.oneof(
              {
                weight: 3,
                arbitrary: fc
                  .tuple(boundary, boundary)
                  .map(([left, right]) =>
                    compare(left, right) <= 0
                      ? { start: left, end: right }
                      : { start: right, end: left },
                  ),
              },
              // A range holding only a paragraph mark, which held nothing:
              // the new words must stay out of it.
              {
                weight: 1,
                arbitrary: fc
                  .nat({ max: paragraphs.length - 2 })
                  .map((paragraph) => ({
                    start: {
                      paragraph,
                      at: paragraphs[paragraph]?.length ?? 0,
                    },
                    end: { paragraph: paragraph + 1, at: 0 },
                  })),
              },
            ),
            fc.oneof(
              { weight: 3, arbitrary: fc.constant(undefined) },
              { weight: 1, arbitrary: fc.constant("last" as const) },
            ),
          )
          .map(([{ start, end }, reference]) =>
            reference === undefined
              ? { start, end }
              : { start, end, reference },
          ),
        { minLength: 1, maxLength: 2 },
      ),
      replaced: fc
        .tuple(
          replaced,
          cut,
          cut,
          fc.oneof(
            { weight: 2, arbitrary: fc.constant(undefined) },
            { weight: 1, arbitrary: fc.constant("pastMarkers" as const) },
          ),
        )
        .map(([{ paragraph, from, to }, fromCut, toCut, fromSide]) => {
          // Characters into the segment after a boundary; none past the last.
          const into = (at: number, count: number) =>
            Math.min(
              count,
              (paragraphs[paragraph]?.[at]?.text.length ?? 1) - 1,
            );
          const cuts = {
            paragraph,
            from,
            to,
            fromCut: into(from, fromCut),
            toCut: into(to, toCut),
          };
          if (fromSide === undefined || cuts.fromCut > 0) return cuts;
          return Object.assign(cuts, { fromSide });
        }),
      author: fc.constantFrom(...AUTHORS, "C" as const),
    });
  })
  .filter(
    ({ ranges, replaced: { from, to, fromCut, toCut } }) =>
      (from < to || (from === to && fromCut < toCut)) &&
      ranges.every(({ start, end }) => compare(start, end) < 0),
  );

/**
 * The guard's kind, which uniform boundaries rarely draw: a range holding
 * only a whole replaced paragraph and ending in the next one, whose opening
 * stands in a range that held nothing (a paragraph mark): the rule would put
 * the new words before that opening, inside the empty range.
 */
const guardCaseArbitrary: fc.Arbitrary<Case> = fc
  .array(fc.array(segment, { minLength: 1, maxLength: 3 }), {
    minLength: 3,
    maxLength: 4,
  })
  .chain((paragraphs) =>
    fc
      .tuple(
        fc.nat({ max: paragraphs.length - 3 }),
        fc.constantFrom(...AUTHORS, "C" as const),
      )
      .map(([mark, author]): Case => {
        const paragraph = mark + 1;
        return {
          paragraphs,
          ranges: [
            {
              start: { paragraph, at: 0 },
              end: { paragraph: paragraph + 1, at: 0 },
            },
            {
              start: { paragraph: mark, at: paragraphs[mark]?.length ?? 0 },
              end: { paragraph, at: 0 },
            },
          ],
          replaced: {
            paragraph,
            from: 0,
            to: paragraphs[paragraph]?.length ?? 0,
            fromCut: 0,
            toCut: 0,
            fromSide: "pastMarkers",
          },
          author,
        };
      }),
  );

/** Every case the rule's properties draw. */
const drawnCase = fc.oneof(
  { weight: 4, arbitrary: caseArbitrary },
  { weight: 1, arbitrary: guardCaseArbitrary },
);

/** The segments of the replaced paragraph the replacement takes words of. */
const touchedSegments = (drawn: Case) => {
  const { paragraph, from, to, fromCut, toCut } = drawn.replaced;
  const segments = drawn.paragraphs[paragraph] ?? [];
  const startOf = (index: number) =>
    segments
      .slice(0, index)
      .map(({ text }) => text)
      .join("").length;
  const first = startOf(from) + fromCut;
  const last = startOf(to) + toCut;
  return segments.flatMap((piece, at) =>
    startOf(at) < last && startOf(at) + piece.text.length > first
      ? [
          {
            segment: piece,
            at,
            whole:
              startOf(at) >= first && startOf(at) + piece.text.length <= last,
          },
        ]
      : [],
  );
};

/**
 * The replacement takes whole a deletion of another author's in a range
 * whose every other segment, its author's struck words aside, it also takes
 * whole: the direct edit removes that deletion and so empties the range,
 * while the tracked one leaves it to its author, still holding the range.
 */
const takesOthersDeletionInRange = ([drawn]: [Case]): boolean => {
  const { paragraph } = drawn.replaced;
  const taken = touchedSegments(drawn).filter(({ whole }) => whole);
  const takes = (index: number, at: number) =>
    index === paragraph && taken.some((piece) => piece.at === at);
  return drawn.ranges.some(({ start, end }) => {
    const held = drawn.paragraphs.flatMap((pieces, index) =>
      pieces.flatMap((piece, at) =>
        compare(start, { paragraph: index, at }) <= 0 &&
        compare({ paragraph: index, at: at + 1 }, end) <= 0 &&
        piece.struck !== drawn.author
          ? [{ segment: piece, index, at }]
          : [],
      ),
    );
    return (
      held.some(
        ({ segment: { struck } }) =>
          struck !== undefined && struck !== drawn.author,
      ) && held.every(({ index, at }) => takes(index, at))
    );
  });
};

const OTHERS_DELETION_IN_RANGE_REPLACED = {
  family: "replacement taking another author's deletion in a range",
  fingerprint: "bcb334e39cded98d",
  matches: takesOthersDeletionInRange,
} as const satisfies KnownPropertyFailure<[Case]>;

/**
 * Whether a leaf is absent from the view `author`'s deletions leave once
 * accepted: struck by them, or a marker of a comment that retires.
 */
const goneIn =
  (author: string, retired: ReadonlySet<number>) =>
  ({ node, ancestors }: LeafSpan): boolean =>
    ancestors.some(
      (record) => record.type === "deletion" && record.info.author === author,
    ) ||
    ((node.type === "commentReference" ||
      node.type === "commentRangeStart" ||
      node.type === "commentRangeEnd") &&
      retired.has(node.id));

/**
 * The gap `raw` of `content` in the view without the leaves `gone` names:
 * the characters and the markers that stand before it there, so a stretch
 * keeps the markers it held.
 */
const inViewOf = (
  content: readonly ParagraphContent[],
  raw: At,
  gone: (span: LeafSpan) => boolean,
): At => {
  const at = atOffset(0);
  let markersAtRaw = 0;
  for (const span of leafSpans(content)) {
    const { before: start, after: end } = span;
    if (start.offset > raw.offset) break;
    if (start.offset === raw.offset) {
      if (end.offset > start.offset) break;
      markersAtRaw += 1;
      if (markersAtRaw > raw.zeroWidthBefore) break;
    }
    if (gone(span)) continue;
    const width = Math.min(raw.offset, end.offset) - start.offset;
    if (width > 0) {
      at.offset += width;
      at.zeroWidthBefore = 0;
    } else at.zeroWidthBefore += 1;
  }
  return at;
};

/** The branches of the rule a case reached. */
type Reached = { among: number; before: number; guard: number };

/**
 * The rule (`rangeEndAfterDeletion`) for one case, directly and accepted,
 * tallying the branches it reached in `reached`.
 */
const checkKeepsRange = (drawn: Case, reached: Reached): void => {
  const { document, before, segmentStarts } = build(drawn);
  const { paragraph, from, to, fromCut, toCut } = drawn.replaced;
  const prefixes = before[paragraph];
  const starts = segmentStarts[paragraph];
  if (prefixes === undefined || starts === undefined)
    throw new TypeError("Missing paragraph");
  const offset = (at: number, cut: number) =>
    cut === 0
      ? contentWidth(prefixes[at] ?? [])
      : contentWidth(starts[at] ?? []) + cut;
  // Past the markers at `from`: past its references, then its
  // zero-width markers.
  const markersAtFrom = (starts[from] ?? []).slice(
    (prefixes[from] ?? []).length,
  );
  const pastMarkers = {
    offset: contentWidth(starts[from] ?? []),
    zeroWidthBefore:
      markersAtFrom.length -
      1 -
      markersAtFrom.findLastIndex(({ type }) => type === "commentReference"),
  };
  const fromSide = drawn.replaced.fromSide;
  const segments = drawn.paragraphs[paragraph] ?? [];
  const options = {
    document,
    blockId: paraId(paragraph),
    from:
      fromSide === "pastMarkers"
        ? pastMarkers
        : atOffset(offset(from, fromCut)),
    to: atOffset(offset(to, toCut)),
  };
  // The characters of a segment in the replaced paragraph that the
  // stretch takes.
  const taken = (at: number) => {
    const length = segments[at]?.text.length ?? 0;
    let first = 0;
    if (at < from) first = length;
    else if (at === from) first = fromCut;
    let last = length;
    if (at > to) last = 0;
    else if (at === to) last = toCut;
    return { first, last, length };
  };
  const outside = (index: number, at: number) => {
    if (index !== paragraph) return true;
    const { first, last, length } = taken(at);
    return first >= last || first > 0 || last < length;
  };
  // What a range holds besides the replaced words, its author's
  // struck words aside.
  const holdsElse = ({ start, end }: Case["ranges"][number]) =>
    drawn.paragraphs.some((pieces, index) =>
      pieces.some(
        ({ struck }, at) =>
          compare(start, { paragraph: index, at }) <= 0 &&
          compare({ paragraph: index, at: at + 1 }, end) <= 0 &&
          struck !== drawn.author &&
          outside(index, at),
      ),
    );
  // Whether a range opens before the replaced words in their
  // paragraph, in the author's view.
  const opensBefore = ({ start }: Case["ranges"][number]) =>
    start.paragraph === paragraph &&
    (start.at < from ||
      (start.at === from && (fromCut > 0 || fromSide === "pastMarkers")));
  // Whether a range holds some of the replaced words standing, and
  // no word another author struck.
  const holdsReplaced = ({ start, end }: Case["ranges"][number]) => {
    const held = segments.filter(
      ({ struck }, at) =>
        compare(start, { paragraph, at }) <= 0 &&
        compare({ paragraph, at: at + 1 }, end) <= 0 &&
        struck !== drawn.author &&
        taken(at).first < taken(at).last,
    );
    return held.length > 0 && held.every(({ struck }) => struck === undefined);
  };
  const endsPast = ({ end }: Case["ranges"][number]) =>
    end.paragraph > paragraph;
  // The author's earlier deletions read as gone to the tracked edit, so
  // it compares with the direct edit on the document they leave.
  const view = accept(document, revisionsBy(document, drawn.author));
  const retired = new Set(commentIds(document));
  for (const id of commentIds(view)) retired.delete(id);
  // A range opening among the replaced words and ending past them:
  // its marker stays before the new words.
  const opensAmong = (range: Case["ranges"][number], id: number) =>
    !retired.has(id) &&
    range.start.paragraph === paragraph &&
    !opensBefore(range) &&
    (range.start.at < to || (range.start.at === to && toCut > 0)) &&
    compare(range.end, { paragraph, at: to }) > 0;
  // A range opening among the words and kept past them takes the new
  // words, and so does any range opening before it that ends past them.
  const keptAmong = drawn.ranges.some(opensAmong);
  const keeps = drawn.ranges.flatMap((range, id) =>
    holdsElse(range) ||
    (endsPast(range) && !opensBefore(range)) ||
    (keptAmong &&
      opensBefore(range) &&
      compare(range.end, { paragraph, at: to }) > 0)
      ? [id]
      : [],
  );
  // A range that held nothing: no words, struck or standing, between its
  // markers.
  const heldNothing = ({ start, end }: Case["ranges"][number]) =>
    !drawn.paragraphs.some((pieces, index) =>
      pieces.some(
        (_, at) =>
          compare(start, { paragraph: index, at }) <= 0 &&
          compare({ paragraph: index, at: at + 1 }, end) <= 0,
      ),
    );
  // Markers in document order: at a shared boundary ranges come in the
  // order drawn, each range's end before its start (`build`).
  type Marker = {
    at: Case["ranges"][number]["start"];
    id: number;
    end: boolean;
  };
  const precedes = (left: Marker, right: Marker) => {
    const order = compare(left.at, right.at);
    if (order !== 0) return order < 0;
    if (left.id !== right.id) return left.id < right.id;
    return left.end && !right.end;
  };
  // Whether a marker stands inside another range that held nothing.
  const inEmpty = (marker: Marker) =>
    drawn.ranges.some(
      (other, id) =>
        id !== marker.id &&
        heldNothing(other) &&
        precedes({ at: other.start, id, end: false }, marker) &&
        precedes(marker, { at: other.end, id, end: true }),
    );
  const opensInEmpty = (range: Case["ranges"][number], id: number) =>
    inEmpty({ at: range.start, id, end: false });
  // The new words never go into a range that held nothing, so a range
  // whose opening stands in one may take them rather than retire.
  const wouldRetire = drawn.ranges.flatMap((range, id) =>
    opensBefore(range) &&
    holdsReplaced(range) &&
    !holdsElse(range) &&
    !keptAmong
      ? [id]
      : [],
  );
  const retires = wouldRetire.filter((id) => {
    const range = drawn.ranges[id];
    if (range === undefined) throw new TypeError("Missing range");
    return !opensInEmpty(range, id);
  });
  if (
    drawn.ranges.some(
      (range, id) =>
        opensAmong(range, id) &&
        endsPast(range) &&
        holdsReplaced(range) &&
        !holdsElse(range),
    )
  )
    reached.among += 1;
  if (drawn.ranges.some((range, id) => retires.includes(id) && endsPast(range)))
    reached.before += 1;
  // Where the rule would put the words, before the opening of such a range
  // ending past them, a range that held nothing is open: the guard moves
  // them, and the range keeps them.
  if (
    wouldRetire.some((id) => {
      const range = drawn.ranges[id];
      if (range === undefined) throw new TypeError("Missing range");
      return !retires.includes(id) && endsPast(range);
    })
  )
    reached.guard += 1;
  // A comment its author's earlier deletions retire is gone before the
  // replacement.
  const kept = keeps.filter((id) => !retired.has(id));
  const source = document.package.document.content[paragraph];
  if (source?.type !== "paragraph") throw new TypeError("Missing paragraph");
  const inView = (raw: At) =>
    inViewOf(source.content, raw, goneIn(drawn.author, retired));
  const direct = replace({
    ...options,
    document: view,
    from: inView(options.from),
    to: inView(options.to),
  });
  expect(commentIds(direct)).toEqual(expect.arrayContaining(kept));
  for (const id of retires) expect(commentIds(direct)).not.toContain(id);
  const pending = replace({ ...options, author: drawn.author });
  const mine = revisionsBy(pending, drawn.author);
  const accepted = accept(pending, mine);
  expect(commentIds(accepted)).toEqual(commentIds(direct));
  expect(commentIds(accepted)).toEqual(expect.arrayContaining(kept));
  for (const id of retires) expect(commentIds(accepted)).not.toContain(id);
  // Rejecting the replacement restores the document. The new deletion joins
  // the author's adjacent pending one, so it is rejected with all of the
  // author's revisions, on both sides.
  const rejected = resolve(pending, mine, REVISION_DECISIONS.REJECT);
  const restored = resolve(
    document,
    revisionsBy(document, drawn.author),
    REVISION_DECISIONS.REJECT,
  );
  expect(layoutOf(rejected)).toEqual(layoutOf(restored));
  expect(commentIds(rejected)).toEqual(commentIds(restored));
};

test(
  "a replacement keeps a comment whose range opens among the replaced words and ends past them, and retires one opening before them that keeps nothing else, directly and accepted",
  async () => {
    await assertKnownProperty(
      fc.property(drawnCase, (drawn) =>
        checkKeepsRange(drawn, { among: 0, before: 0, guard: 0 }),
      ),
      {
        id: "replacement keeps a range ending past it",
        numRuns: 300,
        expectedFailures: [OTHERS_DELETION_IN_RANGE_REPLACED],
        examples: [
          // Replacing only the author’s struck words must agree with insertion in the accepted view.
          [
            {
              paragraphs: [
                [{ text: "ab", struck: "B" }],
                [{ text: "ab", struck: "A" }],
                [
                  { text: "f", struck: "B" },
                  { text: "f", struck: "B" },
                ],
              ],
              ranges: [
                {
                  start: { paragraph: 0, at: 1 },
                  end: { paragraph: 2, at: 0 },
                },
              ],
              replaced: {
                paragraph: 1,
                from: 0,
                to: 1,
                fromCut: 0,
                toCut: 0,
                fromSide: "pastMarkers",
              },
              author: "A",
            },
          ],
          // A range opening before the words, in a range that held nothing:
          // rejecting the replacement keeps the empty range.
          [
            {
              paragraphs: [
                [{ text: "ab", struck: "B" }],
                [{ text: "ab", struck: "B" }, { text: "f" }],
                [
                  { text: "cde", struck: "B" },
                  { text: "f", struck: "B" },
                ],
              ],
              ranges: [
                {
                  start: { paragraph: 1, at: 0 },
                  end: { paragraph: 2, at: 0 },
                },
                {
                  start: { paragraph: 0, at: 1 },
                  end: { paragraph: 1, at: 0 },
                  reference: "last",
                },
              ],
              replaced: { paragraph: 1, from: 0, to: 2, fromCut: 1, toCut: 0 },
              author: "A",
            },
          ],
          // A range opening before the words, its opening inside a range
          // that held nothing: the words stay out of that range.
          [
            {
              paragraphs: [
                [{ text: "ab" }],
                [{ text: "f" }],
                [{ text: "cde" }],
              ],
              ranges: [
                {
                  start: { paragraph: 1, at: 0 },
                  end: { paragraph: 2, at: 0 },
                },
                {
                  start: { paragraph: 0, at: 1 },
                  end: { paragraph: 1, at: 0 },
                  reference: "last",
                },
              ],
              replaced: {
                paragraph: 1,
                from: 0,
                to: 1,
                fromCut: 0,
                toCut: 0,
                fromSide: "pastMarkers",
              },
              author: "A",
            },
          ],
          // An earlier deletion of the author's sends the words past a
          // range's end, where a range that held nothing is open.
          [
            {
              paragraphs: [
                [{ text: "ab", struck: "A" }, { text: "f" }],
                [{ text: "cde" }],
              ],
              ranges: [
                {
                  start: { paragraph: 0, at: 2 },
                  end: { paragraph: 1, at: 0 },
                },
                {
                  start: { paragraph: 0, at: 0 },
                  end: { paragraph: 0, at: 2 },
                },
              ],
              replaced: { paragraph: 0, from: 1, to: 2, fromCut: 0, toCut: 0 },
              author: "A",
            },
          ],
          // The replacement takes another author's deletion in a range.
          [
            {
              paragraphs: [
                [
                  { text: "ab", struck: "A" },
                  { text: "ab", struck: "B" },
                  { text: "ab" },
                ],
                [{ text: "f" }],
              ],
              ranges: [
                {
                  start: { paragraph: 0, at: 0 },
                  end: { paragraph: 0, at: 1 },
                },
              ],
              replaced: {
                paragraph: 0,
                from: 0,
                to: 3,
                fromCut: 0,
                toCut: 0,
                fromSide: "pastMarkers",
              },
              author: "B",
            },
          ],
          // A range opening among the replaced words past one opening before
          // them, both up to the next paragraph's start: both keep them.
          [
            {
              paragraphs: [
                [{ text: "ab", struck: "A" }, { text: "f" }],
                [{ text: "cde" }],
              ],
              ranges: [
                {
                  start: { paragraph: 0, at: 0 },
                  end: { paragraph: 1, at: 0 },
                },
                {
                  start: { paragraph: 0, at: 1 },
                  end: { paragraph: 1, at: 0 },
                },
              ],
              replaced: { paragraph: 0, from: 1, to: 2, fromCut: 0, toCut: 0 },
              author: "A",
            },
          ],
          // A range opening before the replaced words, up to the next
          // paragraph's start, retires; one opening among them keeps them.
          ...(["pastMarkers", undefined] as const).map((fromSide): [Case] => [
            {
              paragraphs: [[{ text: "f" }], [{ text: "cde" }]],
              ranges: [
                {
                  start: { paragraph: 0, at: 0 },
                  end: { paragraph: 1, at: 0 },
                },
              ],
              replaced: {
                paragraph: 0,
                from: 0,
                to: 1,
                fromCut: 0,
                toCut: 0,
                ...(fromSide === undefined ? {} : { fromSide }),
              },
              author: "A",
            },
          ]),
          // Ranges opening among the replaced words, one ending at the next
          // paragraph's start.
          [
            {
              paragraphs: [
                [{ text: "ab", struck: "A" }, { text: "f" }],
                [
                  { text: "cde", struck: "A" },
                  { text: "f" },
                  { text: "cde", struck: "A" },
                ],
              ],
              ranges: [
                {
                  start: { paragraph: 0, at: 0 },
                  end: { paragraph: 1, at: 2 },
                  reference: "last",
                },
                {
                  start: { paragraph: 0, at: 0 },
                  end: { paragraph: 1, at: 0 },
                },
              ],
              replaced: { paragraph: 0, from: 0, to: 2, fromCut: 0, toCut: 0 },
              author: "A",
            },
          ],
          // The tracked stretch keeps the markers before the author's struck
          // words at its end.
          [
            {
              paragraphs: [
                [
                  { text: "cde", struck: "A" },
                  { text: "f" },
                  { text: "ab", struck: "B" },
                ],
                [{ text: "ab", struck: "A" }],
                [{ text: "cde", struck: "A" }],
              ],
              ranges: [
                {
                  start: { paragraph: 0, at: 1 },
                  end: { paragraph: 0, at: 3 },
                },
                {
                  start: { paragraph: 0, at: 2 },
                  end: { paragraph: 2, at: 0 },
                },
              ],
              replaced: { paragraph: 0, from: 0, to: 3, fromCut: 0, toCut: 0 },
              author: "B",
            },
          ],
          [
            {
              paragraphs: [[{ text: "f" }], [{ text: "cde", struck: "A" }]],
              ranges: [
                {
                  start: { paragraph: 0, at: 0 },
                  end: { paragraph: 1, at: 0 },
                },
              ],
              replaced: { paragraph: 0, from: 0, to: 1, fromCut: 0, toCut: 0 },
              author: "A",
            },
          ],
          [
            {
              paragraphs: [
                [
                  { text: "cde", struck: "B" },
                  { text: "f" },
                  { text: "ab", struck: "A" },
                ],
                [
                  { text: "ab" },
                  { text: "ab", struck: "A" },
                  { text: "ab", struck: "A" },
                ],
                [
                  { text: "f", struck: "B" },
                  { text: "ab", struck: "A" },
                ],
              ],
              ranges: [
                {
                  start: { paragraph: 1, at: 1 },
                  end: { paragraph: 2, at: 0 },
                },
                {
                  start: { paragraph: 1, at: 1 },
                  end: { paragraph: 1, at: 2 },
                },
              ],
              replaced: { paragraph: 1, from: 0, to: 3, fromCut: 1, toCut: 0 },
              author: "A",
            },
          ],
          [
            {
              paragraphs: [
                [
                  { text: "ab" },
                  { text: "cde" },
                  { text: "f", struck: "B" },
                  { text: "ab", struck: "B" },
                ],
                [{ text: "cde", struck: "B" }, { text: "f" }],
              ],
              ranges: [
                {
                  start: { paragraph: 0, at: 2 },
                  end: { paragraph: 1, at: 1 },
                },
                {
                  start: { paragraph: 0, at: 1 },
                  end: { paragraph: 0, at: 3 },
                },
              ],
              replaced: { paragraph: 0, from: 1, to: 2, fromCut: 0, toCut: 0 },
              author: "B",
            },
          ],
          [
            {
              paragraphs: [
                [
                  { text: "f", struck: "B" },
                  { text: "ab", struck: "B" },
                ],
                [{ text: "f" }, { text: "f", struck: "B" }],
              ],
              ranges: [
                {
                  start: { paragraph: 0, at: 0 },
                  end: { paragraph: 1, at: 0 },
                },
              ],
              replaced: { paragraph: 0, from: 0, to: 1, fromCut: 0, toCut: 0 },
              author: "B",
            },
          ],
        ],
      },
    );
  },
  propertyTestTimeout(60_000),
);

test(
  "the rule's branches and its guard are reached on a fixed sample of the generator",
  () => {
    const reached = { among: 0, before: 0, guard: 0 };
    checkCoverageSample(
      fc.property(drawnCase, (drawn) => {
        // A case a known family matches proves nothing here.
        fc.pre(!takesOthersDeletionInRange([drawn]));
        checkKeepsRange(drawn, reached);
      }),
      COVERAGE_RUNS,
    );
    expect(reached.among).toBeGreaterThan(0);
    expect(reached.before).toBeGreaterThan(0);
    expect(reached.guard).toBeGreaterThan(0);
  },
  propertyTestTimeout(60_000),
);

/** The paragraph `blockId`'s leaves, each text leaf marked struck or not. */
const textLeavesOf = (document: Document, blockId: string) => {
  const paragraph = document.package.document.content.find(
    (block) => block.type === "paragraph" && block.paraId === blockId,
  );
  if (paragraph?.type !== "paragraph") throw new TypeError("Missing paragraph");
  return leafSpans(paragraph.content).flatMap(({ node, ancestors, before }) =>
    node.type === "text"
      ? [
          {
            text: node.text,
            offset: before.offset,
            struck: ancestors.some(({ type }) => type === "deletion"),
          },
        ]
      : [],
  );
};

/** The paragraph's words that stand, struck ones left out. */
const standingOf = (document: Document, blockId: string): string =>
  textLeavesOf(document, blockId)
    .flatMap(({ text, struck }) => (struck ? [] : [text]))
    .join("");

/** The offset just past the paragraph's first `count` standing characters. */
const pastStanding = (
  document: Document,
  blockId: string,
  count: number,
): number => {
  if (count === 0) return 0;
  let seen = 0;
  for (const { text, offset, struck } of textLeavesOf(document, blockId)) {
    if (struck) continue;
    if (seen + text.length >= count) return offset + count - seen;
    seen += text.length;
  }
  throw new RangeError("Past the paragraph's standing words");
};

/** Each paragraph's text, struck words between dashes. */
const textsOf = (document: Document, paragraphs: number): string[] =>
  Array.from({ length: paragraphs }, (_, index) =>
    textLeavesOf(document, paraId(index))
      .map(({ text, struck }) => (struck ? `-${text}-` : text))
      .join(""),
  );

const MODES = ["tracked", "suggested"] as const;

/**
 * Two or three replacements in turn, each of a stretch of one paragraph's
 * standing words drawn as shares of their length, in any order, by one
 * author.
 */
const sequenceArbitrary = fc
  .tuple(caseArbitrary, fc.boolean())
  .map(([drawn, plain]): Case =>
    // Half the cases strike nothing before the replacements, so the words
    // they strike in turn alone hold the ranges.
    plain
      ? {
          paragraphs: drawn.paragraphs.map((segments) =>
            segments.map(({ text }) => ({ text })),
          ),
          ranges: drawn.ranges,
          replaced: drawn.replaced,
          author: drawn.author,
        }
      : drawn,
  )
  .chain((drawn) =>
    fc.record({
      drawn: fc.constant(drawn),
      steps: fc.array(
        fc.record({
          paragraph: fc.nat({ max: drawn.paragraphs.length - 1 }),
          // Shares of the standing words: the first starts the stretch, the
          // second is how much of the rest it takes.
          start: fc.constantFrom(0, 0, 0.3, 0.6),
          share: fc.constantFrom(1, 1, 0.4, 0.7),
        }),
        { minLength: 2, maxLength: 3 },
      ),
      mode: fc.constantFrom(...MODES),
    }),
  );

type Sequence =
  typeof sequenceArbitrary extends fc.Arbitrary<infer T> ? T : never;

/** The document after `steps`, each replacing a stretch of standing words. */
const replaceInTurn = ({
  document,
  steps,
  mode,
  author,
}: {
  document: Document;
  steps: Sequence["steps"];
  mode: Sequence["mode"];
  author?: string | undefined;
}): Document => {
  let current = document;
  for (const [index, { paragraph, start, share }] of steps.entries()) {
    const blockId = paraId(paragraph);
    const length = standingOf(current, blockId).length;
    const from = Math.floor(start * length);
    const to = from + Math.ceil(share * (length - from));
    if (from === to) continue;
    current = replace({
      document: current,
      blockId,
      from: atOffset(pastStanding(current, blockId, from)),
      to: atOffset(pastStanding(current, blockId, to)),
      author,
      suggestionId: mode === "suggested" ? `s${String(index)}` : undefined,
    });
  }
  return current;
};

test(
  "replacements in turn keep the comments the same ones made directly keep, accepted",
  async () => {
    await assertProperty(
      fc.property(sequenceArbitrary, ({ drawn, steps, mode }) => {
        const { document } = build(drawn);
        const inTurn = (initial: Document, author?: string) =>
          replaceInTurn({ document: initial, steps, mode, author });
        // The author's edits read their own earlier deletions as gone, so
        // the direct edits start from the document with those accepted.
        const direct = inTurn(
          accept(document, revisionsBy(document, drawn.author)),
        );
        const pending = inTurn(document, drawn.author);
        const accepted = accept(pending, revisionsBy(pending, drawn.author));
        const paragraphs = drawn.paragraphs.length;
        expect(textsOf(accepted, paragraphs)).toEqual(
          textsOf(direct, paragraphs),
        );
        assert.ok(
          JSON.stringify(commentIds(accepted)) ===
            JSON.stringify(commentIds(direct)),
          "accepted, the replacements keep other comments than directly",
        );
      }),
      {
        id: "replacements in turn keep the direct comments",
        numRuns: 300,
        examples: [
          // The first edit strikes the only words of a crossing range.
          [
            {
              drawn: {
                paragraphs: [[{ text: "f" }], [{ text: "f" }, { text: "cde" }]],
                ranges: [
                  {
                    start: { paragraph: 0, at: 1 },
                    end: { paragraph: 1, at: 1 },
                  },
                  {
                    start: { paragraph: 0, at: 0 },
                    end: { paragraph: 0, at: 1 },
                  },
                ],
                replaced: {
                  paragraph: 0,
                  from: 0,
                  to: 1,
                  fromCut: 0,
                  toCut: 0,
                },
                author: "A",
              },
              steps: [
                { paragraph: 1, start: 0, share: 1 },
                { paragraph: 0, start: 0, share: 1 },
              ],
              mode: "tracked",
            },
          ],
          [
            {
              drawn: {
                paragraphs: [
                  [{ text: "ab" }],
                  [
                    { text: "f", struck: "A" },
                    { text: "f", struck: "A" },
                  ],
                  [
                    { text: "f" },
                    { text: "f", struck: "B" },
                    { text: "ab", struck: "B" },
                  ],
                ],
                ranges: [
                  {
                    start: { paragraph: 0, at: 1 },
                    end: { paragraph: 2, at: 0 },
                  },
                  {
                    start: { paragraph: 0, at: 0 },
                    end: { paragraph: 0, at: 1 },
                  },
                ],
                replaced: {
                  paragraph: 0,
                  from: 0,
                  to: 1,
                  fromCut: 0,
                  toCut: 0,
                },
                author: "A",
              },
              steps: [
                { paragraph: 0, start: 0, share: 1 },
                { paragraph: 0, start: 0, share: 1 },
              ],
              mode: "tracked",
            },
          ],
          [
            {
              drawn: {
                paragraphs: [
                  [{ text: "ab" }],
                  [{ text: "f" }, { text: "cde" }, { text: "ab" }],
                  [{ text: "f" }, { text: "ab" }],
                ],
                ranges: [
                  {
                    start: { paragraph: 1, at: 1 },
                    end: { paragraph: 1, at: 3 },
                  },
                  {
                    start: { paragraph: 1, at: 1 },
                    end: { paragraph: 2, at: 0 },
                  },
                ],
                replaced: {
                  paragraph: 0,
                  from: 0,
                  to: 1,
                  fromCut: 0,
                  toCut: 0,
                },
                author: "B",
              },
              steps: [
                { paragraph: 1, start: 0, share: 1 },
                { paragraph: 1, start: 0, share: 1 },
              ],
              mode: "tracked",
            },
          ],
        ],
      },
    );
  },
  propertyTestTimeout(60_000),
);

/** A boundary the stretch starts or ends at, before or past its markers. */
type SpanEnd = Boundary & { past: boolean };
type LawCase = { drawn: Case; from: SpanEnd; to: SpanEnd };

const lawCaseArbitrary: fc.Arbitrary<LawCase> = caseArbitrary
  .chain((drawn) => {
    const boundary = fc
      .nat({ max: drawn.paragraphs.length - 1 })
      .chain((paragraph) =>
        fc
          .nat({ max: drawn.paragraphs[paragraph]?.length ?? 0 })
          .map((at) => ({ paragraph, at })),
      );
    const end = fc
      .tuple(boundary, fc.boolean())
      .map(([{ paragraph, at }, past]) => ({ paragraph, at, past }));
    return fc
      .tuple(fc.array(boundary, { maxLength: 2 }), end, end)
      .map(([blockers, left, right]) => {
        const [from, to] =
          compare(left, right) <= 0 ? [left, right] : [right, left];
        return { drawn: { ...drawn, blockers }, from, to };
      });
  })
  .filter(({ from, to }) => compare(from, to) < 0);

/** The segments between the stretch's ends. */
const spanned = ({ drawn, from, to }: LawCase) =>
  drawn.paragraphs.flatMap((segments, paragraph) =>
    segments.filter(
      (_, at) =>
        compare(from, { paragraph, at }) <= 0 &&
        compare({ paragraph, at: at + 1 }, to) <= 0,
    ),
  );

/** The shapes a law case reached. */
type LawShapes = { across: number; pastOpening: number; blocked: number };

/**
 * Over any stretch, across paragraphs and from either side of the markers at
 * its ends: a tracked replacement, accepted, keeps the comments and text the
 * same edit made directly on its author's accepted view keeps, and rejected
 * gives what rejecting the author's revisions gives.
 */
const checkLaws = (lawCase: LawCase, shapes: LawShapes): void => {
  const { drawn, from, to } = lawCase;
  const { document: built, segmentStarts } = build(drawn);
  const pieces = spanned(lawCase);
  // The known family: only the author's struck words.
  fc.pre(pieces.some(({ struck }) => struck === undefined));
  // Past the markers: past the zero-width leaves at the boundary, after
  // any reference there, which is a character wide.
  const gapAt = ({ paragraph, at, past }: SpanEnd): At => {
    const starts = segmentStarts[paragraph]?.[at] ?? [];
    const offset = contentWidth(starts);
    return {
      offset,
      zeroWidthBefore: past ? zeroWidthLeavesAt(starts, offset).length : 0,
    };
  };
  const ends = drawn.ranges.map(({ end }) => end);
  if (from.paragraph < to.paragraph) shapes.across += 1;
  if (to.past && drawn.ranges.some(({ start }) => compare(start, to) === 0))
    shapes.pastOpening += 1;
  if (
    (drawn.blockers ?? []).some((at) =>
      ends.some((end) => compare(at, end) === 0),
    )
  )
    shapes.blocked += 1;
  const options = {
    blockId: paraId(from.paragraph),
    toBlockId: paraId(to.paragraph),
    from: gapAt(from),
    to: gapAt(to),
  };
  // As built, and with anchor kinds recomputed before and after the edit.
  const trips = [(document: Document) => document, withClassifiedAnchors].map(
    (trip) => {
      const document = trip(built);
      const pending = trip(
        replace({ ...options, document, author: drawn.author }),
      );
      return { document, pending, mine: revisionsBy(pending, drawn.author) };
    },
  );
  for (const { document, pending, mine } of trips) {
    const rejected = resolve(pending, mine, REVISION_DECISIONS.REJECT);
    const restored = resolve(
      document,
      revisionsBy(document, drawn.author),
      REVISION_DECISIONS.REJECT,
    );
    expect(layoutOf(rejected)).toEqual(layoutOf(restored));
    expect(commentIds(rejected)).toEqual(commentIds(restored));
  }
  // The known family: words another author struck.
  fc.pre(
    pieces.every(
      ({ struck }) => struck === undefined || struck === drawn.author,
    ),
  );
  const paragraphOf = (index: number) => {
    const block = built.package.document.content[index];
    if (block?.type !== "paragraph") throw new TypeError("Missing paragraph");
    return block.content;
  };
  for (const { document, pending, mine } of trips) {
    const view = accept(document, revisionsBy(document, drawn.author));
    const retired = new Set(commentIds(document));
    for (const id of commentIds(view)) retired.delete(id);
    const gone = goneIn(drawn.author, retired);
    const direct = replace({
      ...options,
      document: view,
      from: inViewOf(paragraphOf(from.paragraph), options.from, gone),
      to: inViewOf(paragraphOf(to.paragraph), options.to, gone),
    });
    const accepted = accept(pending, mine);
    expect(commentIds(accepted)).toEqual(commentIds(direct));
    expect(layoutOf(accepted, true)).toEqual(layoutOf(direct, true));
  }
};

test("crossing comment ranges keep the direct result across earlier deletions and reference positions", () => {
  for (const author of AUTHORS) {
    for (const reference of [undefined, "last"] as const) {
      for (const struck of [undefined, ...AUTHORS]) {
        for (const past of [false, true]) {
          const boundary = { paragraph: 1, at: 0 };
          const drawn: Case = {
            author,
            paragraphs: [
              [{ text: "left" }, { text: "before", struck: author }],
              [
                { text: "middle" },
                { text: "after", ...(struck && { struck }) },
              ],
              [{ text: "right" }],
            ],
            ranges: [
              { start: boundary, end: { paragraph: 2, at: 0 } },
              {
                start: { paragraph: 0, at: 1 },
                end: boundary,
                ...(reference && { reference }),
              },
            ],
            replaced: { paragraph: 1, from: 0, to: 1, fromCut: 0, toCut: 0 },
          };
          checkLaws(
            {
              drawn,
              from: { ...boundary, past },
              to: { paragraph: 1, at: 1, past },
            },
            { across: 0, pastOpening: 0, blocked: 0 },
          );
        }
      }
    }
  }
});

test("joined replacements cross a closing comment inside an earlier deletion", () => {
  for (const author of AUTHORS) {
    for (const reference of [undefined, "last"] as const) {
      for (const struck of [undefined, author] as const) {
        for (const past of [false, true]) {
          const drawn: Case = {
            author,
            paragraphs: [
              [
                { text: "prefix", ...(struck && { struck }) },
                { text: "body" },
                { text: "old", struck: author },
              ],
              [{ text: "old", struck: author }],
              [{ text: "suffix" }],
            ],
            ranges: [
              {
                start: { paragraph: 0, at: 0 },
                end: { paragraph: 1, at: 0 },
                ...(reference && { reference }),
              },
              { start: { paragraph: 0, at: 2 }, end: { paragraph: 2, at: 0 } },
            ],
            replaced: { paragraph: 0, from: 1, to: 3, fromCut: 0, toCut: 0 },
          };
          checkLaws(
            {
              drawn,
              from: { paragraph: 0, at: 1, past: false },
              to: { paragraph: 1, at: 0, past },
            },
            { across: 0, pastOpening: 0, blocked: 0 },
          );
        }
      }
    }
  }
});

// A stretch across paragraphs that empties a range ending past an
// earlier deletion in the next paragraph, where a range that held
// only struck words opens and blocks the gap past the end: the
// words go past the end, and accepting retires both ranges.
const EMPTIED_ACROSS = {
  drawn: {
    paragraphs: [
      [{ text: "cde", struck: "A" }, { text: "f" }],
      [
        { text: "f", struck: "A" },
        { text: "cde", struck: "A" },
      ],
      [{ text: "ab" }],
    ],
    ranges: [
      {
        start: { paragraph: 0, at: 1 },
        end: { paragraph: 1, at: 1 },
      },
      {
        start: { paragraph: 1, at: 0 },
        end: { paragraph: 2, at: 0 },
        reference: "last",
      },
    ],
    replaced: {
      paragraph: 2,
      from: 0,
      to: 1,
      fromCut: 1,
      toCut: 0,
    },
    author: "A",
    blockers: [],
  },
  from: { paragraph: 0, at: 0, past: false },
  to: { paragraph: 1, at: 0, past: false },
} satisfies LawCase;

test(
  "a replacement over any stretch, accepted, gives the direct one, and rejected, restores the document",
  async () => {
    await assertProperty(
      fc.property(lawCaseArbitrary, (lawCase) =>
        checkLaws(lawCase, { across: 0, pastOpening: 0, blocked: 0 }),
      ),
      {
        id: "replacement laws over any stretch",
        numRuns: 300,
        examples: [
          // The author's earlier deletion before the words, a bookmark
          // before a range's end, and a range that held nothing open at the
          // opening of the one the words empty.
          [
            {
              drawn: {
                paragraphs: [
                  [{ text: "ab" }],
                  [{ text: "ab", struck: "A" }, { text: "cde" }, { text: "f" }],
                ],
                ranges: [
                  {
                    start: { paragraph: 1, at: 0 },
                    end: { paragraph: 1, at: 2 },
                  },
                  {
                    start: { paragraph: 0, at: 1 },
                    end: { paragraph: 1, at: 0 },
                    reference: "last",
                  },
                ],
                replaced: {
                  paragraph: 1,
                  from: 1,
                  to: 2,
                  fromCut: 0,
                  toCut: 0,
                },
                author: "A",
                blockers: [{ paragraph: 1, at: 2 }],
              },
              from: { paragraph: 1, at: 1, past: false },
              to: { paragraph: 1, at: 2, past: false },
            },
          ],
          [EMPTIED_ACROSS],
        ],
      },
    );
  },
  propertyTestTimeout(60_000),
);

test(
  "the law cases reach stretches across paragraphs, past an opening and with a blocked end",
  () => {
    const shapes = { across: 0, pastOpening: 0, blocked: 0 };
    checkCoverageSample(
      fc.property(lawCaseArbitrary, (lawCase) => checkLaws(lawCase, shapes)),
      COVERAGE_RUNS,
    );
    expect(shapes.across).toBeGreaterThan(0);
    expect(shapes.pastOpening).toBeGreaterThan(0);
    expect(shapes.blocked).toBeGreaterThan(0);
  },
  propertyTestTimeout(60_000),
);

test("a replacement across paragraphs that empties a range puts its words past the range's end, and accepting it retires both ranges", () => {
  checkLaws(EMPTIED_ACROSS, { across: 0, pastOpening: 0, blocked: 0 });
  const { document } = build(EMPTIED_ACROSS.drawn);
  const pending = replace({
    blockId: paraId(0),
    toBlockId: paraId(1),
    from: { offset: 0, zeroWidthBefore: 0 },
    to: { offset: 0, zeroWidthBefore: 0 },
    document,
    author: "A",
  });
  expect(layoutOf(pending).at(1)).toBe(
    "deletion:A(commentRangeStart:1)|deletion:A(f)|commentRangeEnd:0|insertion:A(new)|commentReference:0|deletion:A(cde)",
  );
  const accepted = accept(pending, revisionsBy(pending, "A"));
  expect(layoutOf(accepted)).toEqual(["new", "ab"]);
  expect(commentIds(accepted)).toEqual([]);
});
