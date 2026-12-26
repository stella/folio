import { panic } from "better-result";
/**
 * A paragraph break and one tracked deletion of the same paragraph leave each
 * comment and bookmark boundary inside a record or outside any, as it stood,
 * and records the source keeps apart stay apart, whatever is decided about
 * the two, in either order or at once. What must stand is read from the
 * pending document and the decisions; with both rejected, also from the
 * source. Which record a character or boundary belongs to is read from the
 * source.
 *
 * Whether the pieces of one source record join again is not checked here, nor
 * that a record holding nothing authored stays apart.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent, Run } from "../../model/document";
import { applyDocumentOp } from "../apply";
import { childNodes, type InlineNode } from "../leaves";
import { paragraphLength } from "../offsets";
import { isAddedRevision, isTrackedWrapper } from "../review";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

setDefaultTimeout(propertyTestTimeout(60_000));

const SOURCE_ID = "00000001";
const SPLIT_ID = "10000000";
const DATES = ["2026-03-04T05:00:00Z", "2026-03-04T05:00:01Z"] as const;

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

type Child =
  | Run
  | Extract<
      ParagraphContent,
      { type: "commentRangeStart" | "commentReference" | "bookmarkStart" }
    >;
type RecordOf = (...content: Child[]) => ParagraphContent;

const RECORDS = {
  "text-direction wrapper": (...content: Child[]): ParagraphContent => ({
    type: "inlineWrapper",
    kind: "bidi",
    control: "embedding",
    content,
  }),
  "content control": (...content: Child[]): ParagraphContent => ({
    type: "inlineSdt",
    properties: { sdtType: "richText", tag: "clause" },
    content: content.filter((child) => child.type !== "commentReference"),
  }),
  link: (...content: Child[]): ParagraphContent => ({
    type: "hyperlink",
    rId: "rId9",
    href: "https://example.org",
    children: content.filter((child) => child.type !== "commentReference"),
  }),
} as const satisfies Record<string, RecordOf>;

const comment = { type: "commentRangeStart", id: 1 } as const;
const commentEnd = { type: "commentRangeEnd", id: 1 } as const;
const reference = { type: "commentReference", id: 1 } as const;
const bookmark = { type: "bookmarkStart", id: 2, name: "_Ref2" } as const;
const bookmarkEnd = { type: "bookmarkEnd", id: 2 } as const;

const SOURCES: readonly ((record: RecordOf) => ParagraphContent[])[] = [
  (record) => [record(run("abc")), comment, record(run("de"))],
  (record) => [record(run("abc")), comment, record(reference), run("t")],
  (record) => [record(run("ab")), bookmark, bookmarkEnd, record(run("cde"))],
  (record) => [run("t"), record(reference), commentEnd, record(run("abc"))],
  (record) => [record(run("abc"), comment), record(run("de"))],
  (record) => [record(run("abc")), record(comment, run("de"))],
  (record) => [record(run("abc")), comment, record()],
];

type Edit =
  | { kind: "split"; at: number; inNew: boolean }
  | { kind: "delete"; from: number; to: number; inNew: boolean };

const offset = fc.nat({ max: 5 });
const split: fc.Arbitrary<Edit> = fc.record({
  kind: fc.constant("split"),
  at: offset,
  inNew: fc.constant(false),
});
const deletion: fc.Arbitrary<Edit> = fc.record({
  kind: fc.constant("delete"),
  from: offset,
  to: offset,
  inNew: fc.boolean(),
});
const edits = fc.oneof(fc.tuple(split, deletion), fc.tuple(deletion, split));

const paragraphsOf = (document: Document) =>
  document.package.document.content.map((block) =>
    block.type === "paragraph"
      ? block
      : panic("The document holds only paragraphs."),
  );

const opFor = (document: Document, edit: Edit, index: number): DocumentOp => {
  const paragraphs = paragraphsOf(document);
  const paragraph =
    paragraphs.find(
      ({ paraId }) => paraId === (edit.inNew ? SPLIT_ID : SOURCE_ID),
    ) ?? paragraphs[0];
  if (paragraph?.paraId === undefined)
    return panic("The document holds its paragraph.");
  const { paraId } = paragraph;
  const length = paragraphLength(paragraph);
  const at = (position: number) => ({
    story: OP_STORIES.MAIN,
    blockId: paraId,
    offset: position % (length + 1),
  });
  const tracked = {
    newIds: {
      revision: Array.from({ length: 24 }, (_, id) => 1000 + index * 100 + id),
      control: Array.from({ length: 12 }, (_, id) => 5000 + index * 100 + id),
    },
    revision: {
      id: index + 1,
      author: "Reviewer",
      date: DATES[index] ?? panic("Each edit has a date."),
    },
  };
  switch (edit.kind) {
    case "split":
      return {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: at(edit.at),
        newBlockId: SPLIT_ID,
        ...tracked,
      };
    case "delete": {
      const [from, to] = [at(edit.from), at(edit.to)];
      return {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        ...(from.offset <= to.offset ? { from, to } : { from: to, to: from }),
        ...tracked,
      };
    }
    default: {
      const unhandled: never = edit;
      return unhandled;
    }
  }
};

/** Every character, boundary and paragraph end that stands, in order. */
const standingIn = (
  document: Document,
  decided: ReadonlyMap<string, RevisionDecision>,
): string[] => {
  const standing: string[] = [];
  const stays = (added: boolean, date: string | undefined): boolean =>
    added ===
    ((decided.get(date ?? "") ?? panic("Every change is decided.")) ===
      REVISION_DECISIONS.ACCEPT);
  const visit = (node: InlineNode, depth: number): void => {
    if (isTrackedWrapper(node)) {
      if (stays(isAddedRevision(node), node.info.date))
        for (const child of node.content) visit(child, depth);
      return;
    }
    if (node.type === "text") {
      standing.push(...node.text);
      return;
    }
    const children = childNodes(node);
    if (children === undefined) {
      // Where a boundary stands is the number of records it is in.
      standing.push(`${node.type} in ${depth}`);
      return;
    }
    for (const child of children)
      visit(child, node.type === "run" ? depth : depth + 1);
  };
  for (const { content, pPrMark } of paragraphsOf(document)) {
    for (const node of content) visit(node, 0);
    if (
      pPrMark === undefined ||
      stays(pPrMark.kind === "ins", pPrMark.info.date)
    )
      standing.push("paragraph end");
  }
  return standing;
};

/** The authored characters and boundaries each outermost record holds. */
const recordsOf = (document: Document): string[][] =>
  paragraphsOf(document).flatMap(({ content }) =>
    content
      .filter((node) => node.type !== "run")
      .map((node) => {
        const held: string[] = [];
        const visit = (child: InlineNode): void => {
          if (child.type === "text") held.push(...child.text);
          else if (childNodes(child) === undefined) held.push(child.type);
          for (const inner of childNodes(child) ?? []) visit(inner);
        };
        if (childNodes(node) !== undefined) visit(node);
        return held;
      }),
  );

const resolved = (
  document: Document,
  changes: readonly number[],
  decision: RevisionDecision,
): Document => {
  const dates = new Set<string | undefined>(changes.map((at) => DATES[at]));
  const ids = new Set<number>();
  const collect = (node: InlineNode): void => {
    if (isTrackedWrapper(node) && dates.has(node.info.date))
      ids.add(node.info.id);
    for (const child of childNodes(node) ?? []) collect(child);
  };
  for (const { content, pPrMark } of paragraphsOf(document)) {
    for (const node of content) collect(node);
    if (pPrMark !== undefined && dates.has(pPrMark.info.date))
      ids.add(pPrMark.info.id);
  }
  if (ids.size === 0) return document;
  return applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [...ids],
    decision,
  }).unwrap().document;
};

const DECISIONS = Object.values(REVISION_DECISIONS);

const expectInPlace = (
  kind: keyof typeof RECORDS,
  source: (record: RecordOf) => ParagraphContent[],
  pair: readonly [Edit, Edit],
): void => {
  let pending: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: SOURCE_ID,
            content: source(RECORDS[kind]),
          },
        ],
        comments: [{ id: 1, author: "Author", content: [] }],
      },
    },
  };
  const authored = standingIn(pending, new Map());
  const sourceRecords = recordsOf(pending);
  for (const [index, edit] of pair.entries()) {
    const applied = applyDocumentOp(pending, opFor(pending, edit, index));
    // An empty range, or one a pending change refuses, makes no case.
    fc.pre(applied.isOk());
    pending = applied.unwrap().document;
  }
  for (const first of DECISIONS)
    for (const second of DECISIONS) {
      const expected = standingIn(
        pending,
        new Map([
          [DATES[0], first],
          [DATES[1], second],
        ]),
      );
      if (first === REVISION_DECISIONS.REJECT && second === first)
        expect(expected).toEqual(authored);
      const results = {
        "first, then second": resolved(
          resolved(pending, [0], first),
          [1],
          second,
        ),
        "second, then first": resolved(
          resolved(pending, [1], second),
          [0],
          first,
        ),
        ...(first === second
          ? { "at once": resolved(pending, [0, 1], first) }
          : {}),
      };
      for (const [order, result] of Object.entries(results)) {
        for (const held of recordsOf(result))
          expect({
            order,
            first,
            second,
            held,
            from: sourceRecords.filter((record) =>
              held.some((item) => record.includes(item)),
            ).length,
          }).toEqual({
            order,
            first,
            second,
            held,
            from: held.length === 0 ? 0 : 1,
          });
        expect({
          order,
          first,
          second,
          standing: standingIn(result, new Map()),
        }).toEqual({ order, first, second, standing: expected });
      }
    }
};

test("a paragraph break and one deletion: no comment or bookmark boundary moves into or out of a record and no two records join, in any decision, order or batching", async () => {
  await assertProperty(
    fc.property(
      fc.constantFrom("text-direction wrapper", "content control", "link"),
      fc.constantFrom(...SOURCES),
      edits,
      expectInPlace,
    ),
    {
      id: "a paragraph break and one deletion: no comment or bookmark boundary moves into or out of a record and no two records join, in any decision, order or batching",
      numRuns: 1500,
    },
  );
});
