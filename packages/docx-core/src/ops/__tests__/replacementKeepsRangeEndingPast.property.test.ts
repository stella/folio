/**
 * A replacement never retires a comment whose range ends past the replaced
 * words: the new words go into that range, or beside the words struck
 * earlier that still hold it open. That holds directly and once a tracked
 * replacement is accepted, over ranges across paragraphs, words struck in
 * any paragraph by either author, and whole-paragraph replacements.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";
import assert from "node:assert/strict";

import {
  assertKnownProperty,
  assertProperty,
  type KnownPropertyFailure,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import { leafSpans } from "../leaves";
import { contentWidth } from "../offsets";
import { DOCUMENT_OP_TYPES, OP_STORIES, REVISION_DECISIONS } from "../types";

const DATE = "2026-01-01T00:00:00Z";
const AUTHORS = ["A", "B"] as const;

type Segment = { text: string; struck?: (typeof AUTHORS)[number] };
/** A gap between two segments of a paragraph, or at either end. */
type Boundary = { paragraph: number; at: number };
type Case = {
  paragraphs: Segment[][];
  ranges: { start: Boundary; end: Boundary }[];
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
  };
  author: (typeof AUTHORS)[number] | "C";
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
const build = ({ paragraphs, ranges }: Case) => {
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
            // Markers sharing a boundary stand in the order the ranges were
            // drawn, so ranges there cross as well as nest.
            for (const [id, { start, end }] of ranges.entries()) {
              if (compare(end, here) === 0)
                content.push(
                  { type: "commentRangeEnd", id },
                  { type: "commentReference", id },
                );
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

/** Each revision's id, with what its records hold. */
const revisions = (document: Document): Map<number, string> => {
  const found = new Map<number, string>();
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
      typeof value.info.id === "number"
    )
      found.set(
        value.info.id,
        `${found.get(value.info.id) ?? ""}${JSON.stringify(value)}`,
      );
    for (const item of Object.values(value)) walk(item);
  };
  walk(document.package.document.content);
  return found;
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

const accept = (document: Document, revisionIds: readonly number[]) =>
  revisionIds.length === 0
    ? document
    : applyDocumentOps(document, [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds,
          decision: REVISION_DECISIONS.ACCEPT,
        },
      ]).unwrap().document;

const commentIds = (document: Document): number[] =>
  (document.package.document.comments ?? []).map(({ id }) => id);

type ReplaceOptions = {
  document: Document;
  blockId: string;
  from: number;
  to: number;
  author?: string;
  suggestionId?: string | undefined;
};
const replace = ({
  document,
  blockId,
  from,
  to,
  author,
  suggestionId,
}: ReplaceOptions): Document => {
  const at = (offset: number) => ({
    story: OP_STORIES.MAIN,
    blockId,
    offset,
    zeroWidthBefore: 0,
  });
  const intent = {
    type: "replaceText" as const,
    from: at(from),
    to: at(to),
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
          // The whole paragraph, the case a split range turns on.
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
          .tuple(boundary, boundary)
          .map(([left, right]) =>
            compare(left, right) <= 0
              ? { start: left, end: right }
              : { start: right, end: left },
          ),
        { minLength: 1, maxLength: 2 },
      ),
      replaced: fc
        .tuple(replaced, cut, cut)
        .map(([{ paragraph, from, to }, fromCut, toCut]) => {
          // Characters into the segment after a boundary; none past the last.
          const into = (at: number, count: number) =>
            Math.min(
              count,
              (paragraphs[paragraph]?.[at]?.text.length ?? 1) - 1,
            );
          return {
            paragraph,
            from,
            to,
            fromCut: into(from, fromCut),
            toCut: into(to, toCut),
          };
        }),
      author: fc.constantFrom(...AUTHORS, "C" as const),
    });
  })
  .filter(
    ({ ranges, replaced: { from, to, fromCut, toCut } }) =>
      (from < to || (from === to && fromCut < toCut)) &&
      ranges.every(({ start, end }) => compare(start, end) < 0),
  );

test(
  "a replacement keeps every comment whose range ends past the replaced words, directly and accepted",
  async () => {
    await assertProperty(
      fc.property(caseArbitrary, (drawn) => {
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
        const options = {
          document,
          blockId: paraId(paragraph),
          from: offset(from, fromCut),
          to: offset(to, toCut),
        };
        const endsPast = drawn.ranges.flatMap(({ end }, id) =>
          end.paragraph > paragraph ||
          (end.paragraph === paragraph && end.at > to)
            ? [id]
            : [],
        );
        const direct = replace(options);
        expect(commentIds(direct)).toEqual(expect.arrayContaining(endsPast));
        const pending = replace({ ...options, author: drawn.author });
        // The edit's revisions: new ones, and an earlier deletion of its
        // author's that its struck words joined. Accepting that one accepts
        // the earlier words too, which a tracked edit already counts gone and
        // a direct one, with no author, does not: only an edit that joined
        // none compares with the direct one.
        const earlier = revisions(document);
        const own = [...revisions(pending)].flatMap(([id, records]) =>
          earlier.get(id) === records ? [] : [id],
        );
        if (own.some((id) => earlier.has(id))) return;
        const accepted = accept(pending, own);
        expect(commentIds(accepted)).toEqual(commentIds(direct));
        expect(commentIds(accepted)).toEqual(expect.arrayContaining(endsPast));
      }),
      { id: "replacement keeps a range ending past it", numRuns: 300 },
    );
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

/**
 * Whether a range only the author's earlier deletions hold crosses another
 * range: the new words must then leave one of the two, which the direct
 * edits, with that range already retired, need not.
 */
const crossesRangeOnlyAuthorHolds = ({ drawn }: Sequence): boolean => {
  const { document } = build(drawn);
  const order: { id: number; side: "start" | "end" }[] = [];
  const open = new Set<number>();
  const held = new Map<number, "author" | "other">();
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph") continue;
    for (const node of block.content) {
      if (node.type === "commentRangeStart") {
        open.add(node.id);
        order.push({ id: node.id, side: "start" });
      } else if (node.type === "commentRangeEnd") {
        open.delete(node.id);
        order.push({ id: node.id, side: "end" });
      } else if (node.type === "run" || node.type === "deletion")
        for (const id of open)
          if (
            node.type === "run" ||
            node.info.author !== drawn.author ||
            held.get(id) === "other"
          )
            held.set(id, "other");
          else held.set(id, "author");
    }
  }
  const at = (id: number, side: "start" | "end") =>
    order.findIndex((marker) => marker.id === id && marker.side === side);
  return [...held].some(
    ([id, by]) =>
      by === "author" &&
      [...held.keys()].some(
        (other) =>
          other !== id &&
          (at(id, "start") < at(other, "start") !==
            at(id, "end") < at(other, "start")) !==
            (at(id, "start") < at(other, "end") !==
              at(id, "end") < at(other, "end")),
      ),
  );
};

const CROSSING_RETIRED_RANGE = {
  family: "crossing range only the author's deletions hold",
  fingerprint: "ef128d91f8799318",
  matches: crossesRangeOnlyAuthorHolds,
} as const satisfies KnownPropertyFailure<Sequence>;

test(
  "replacements in turn keep the comments the same ones made directly keep, accepted",
  async () => {
    await assertKnownProperty(
      fc.property(sequenceArbitrary, ({ drawn, steps, mode }) => {
        const { document } = build(drawn);
        const inTurn = (initial: Document, author?: string) => {
          let current = initial;
          for (const [index, { paragraph, start, share }] of steps.entries()) {
            const blockId = paraId(paragraph);
            const length = standingOf(current, blockId).length;
            const from = Math.floor(start * length);
            const to = from + Math.ceil(share * (length - from));
            if (from === to) continue;
            current = replace({
              document: current,
              blockId,
              from: pastStanding(current, blockId, from),
              to: pastStanding(current, blockId, to),
              author,
              suggestionId:
                mode === "suggested" ? `s${String(index)}` : undefined,
            });
          }
          return current;
        };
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
        expectedFailures: [CROSSING_RETIRED_RANGE],
        examples: [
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
        ],
      },
    );
  },
  propertyTestTimeout(60_000),
);
