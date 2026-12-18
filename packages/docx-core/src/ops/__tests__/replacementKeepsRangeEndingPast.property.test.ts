/**
 * A replacement never retires a comment whose range ends past the replaced
 * words: the new words go into that range, or beside the words struck
 * earlier that still hold it open. That holds directly and once a tracked
 * replacement is accepted, over ranges across paragraphs, words struck in
 * any paragraph by either author, and whole-paragraph replacements.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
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
  replaced: { paragraph: number; from: number; to: number };
  author: (typeof AUTHORS)[number] | "C";
};

const compare = (left: Boundary, right: Boundary) =>
  left.paragraph - right.paragraph || left.at - right.at;

const paraId = (index: number) => `1000000${index}`;

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

/** Each paragraph's content, with the content before each of its boundaries. */
const build = ({ paragraphs, ranges }: Case) => {
  let revision = 100;
  const before: ParagraphContent[][][] = [];
  const document: Document = {
    package: {
      document: {
        content: paragraphs.map((segments, paragraph) => {
          const content: ParagraphContent[] = [];
          const prefixes: ParagraphContent[][] = [];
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
  return { document, before };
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
};
const replace = ({
  document,
  blockId,
  from,
  to,
  author,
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
            revision: { id: ids.revisionId, author, date: DATE },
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
      replaced,
      author: fc.constantFrom(...AUTHORS, "C" as const),
    });
  })
  .filter(
    ({ ranges, replaced: { from, to } }) =>
      from < to && ranges.every(({ start, end }) => compare(start, end) < 0),
  );

test(
  "a replacement keeps every comment whose range ends past the replaced words, directly and accepted",
  async () => {
    await assertProperty(
      fc.property(caseArbitrary, (drawn) => {
        const { document, before } = build(drawn);
        const { paragraph, from, to } = drawn.replaced;
        const prefixes = before[paragraph];
        if (prefixes === undefined) throw new TypeError("Missing paragraph");
        const offset = (at: number) => contentWidth(prefixes[at] ?? []);
        const options = {
          document,
          blockId: paraId(paragraph),
          from: offset(from),
          to: offset(to),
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
