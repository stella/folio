/**
 * A tracked join through a paragraph whose mark already goes runs into the
 * table after it. A table under review cannot receive what runs in, a refusal
 * of its own; any other table that cannot is a shape no tracked join records
 * yet. Paragraphs a pending deletion takes whole between the second paragraph
 * and the table change neither the decision nor, once applied, any word that
 * each decision on the table and on the rest leaves, in either order.
 */
import { describe, expect, test } from "bun:test";

import { storyRevisionIds } from "../../../../../test/reviewProjection";
import type {
  BlockContent,
  Document,
  Paragraph,
  Table,
  TableRow,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const OTHER = { author: "Other", date: "2026-01-01T00:00:00Z" };

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const tableOf = (row: TableRow): Table => ({
  type: "table",
  rows: [row],
});

const cellRow = (cellParagraph: Paragraph): TableRow => ({
  type: "tableRow",
  cells: [{ type: "tableCell", content: [cellParagraph] }],
});

/** The first and second paragraph, the second's mark pending deletion, then `table`. */
const documentBefore = (table: Table): Document => ({
  package: {
    document: {
      content: [
        paragraph("00000001", "first"),
        {
          ...paragraph("00000002", "second"),
          pPrMark: { kind: "del", info: { id: 5, ...OTHER } },
        },
        table,
        paragraph("00000004", "after"),
      ],
    },
  },
});

const documentOf = (content: BlockContent[]): Document => ({
  package: { document: { content } },
});

/** The first paragraph joined, tracked, with the second. */
const joinIn = (document: Document) =>
  applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    nextBlockId: "00000002",
    newIds: { revision: [11, 12, 13] },
    revision: { id: 10, author: "Reviewer", date: "2026-02-03T04:05:06Z" },
  });

const joinReason = (table: Table) => {
  const joined = joinIn(documentBefore(table));
  return joined.isErr() ? joined.error.reason : undefined;
};

describe("a tracked join that would run into the table after it", () => {
  test.each([
    ["tableRowInsertion", DOCUMENT_OP_REFUSAL_REASONS.JOIN_INTO_PENDING_TABLE],
    ["tableRowDeletion", DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE],
  ] as const)("reports the refusal for %s", (type, reason) => {
    expect(
      joinReason(
        tableOf({
          ...cellRow(paragraph("00000003", "cell")),
          structuralChange: {
            type,
            info: { id: 6, ...OTHER },
          },
        }),
      ),
    ).toBe(reason);
  });

  test("is untrackable when the table's first cell starts with a content control", () => {
    expect(
      joinReason(
        tableOf({
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  type: "blockSdt",
                  properties: { sdtType: "richText", id: 20 },
                  content: [paragraph("00000003", "cell")],
                },
                paragraph("00000005", "end"),
              ],
            },
          ],
        }),
      ),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE);
  });
});

const GOING = [0, 1, 2, 3] as const;
const TRAILING_WORDS = ["kept", "deleted"] as const;
const TABLE_REVIEWS = [
  "tableRowInsertion",
  "tableRowDeletion",
  "none",
] as const;
const TABLE_REVIEW_ID = 6;

type RunInShape = {
  trailingWords: (typeof TRAILING_WORDS)[number];
  review: (typeof TABLE_REVIEWS)[number];
};

type RunInCase = RunInShape & { going: (typeof GOING)[number] };

const SHAPES: RunInShape[] = TRAILING_WORDS.flatMap((trailingWords) =>
  TABLE_REVIEWS.map((review) => ({ trailingWords, review })),
);

const RUN_IN_CASES: RunInCase[] = SHAPES.flatMap(({ trailingWords, review }) =>
  GOING.map((going) => ({ trailingWords, review, going })),
);

/** A paragraph whose words and mark another author's pending deletion takes. */
const goingWhole = (paraId: string, text: string, id: number): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [
    {
      type: "deletion",
      info: { id, ...OTHER },
      content: [{ type: "run", content: [{ type: "text", text }] }],
    },
  ],
  pPrMark: { kind: "del", info: { id: id + 1, ...OTHER } },
});

/**
 * The first paragraph, the second with its mark pending deletion, `going`
 * paragraphs a pending deletion takes whole, then a table and a closing one.
 */
const runInDocument = ({ going, trailingWords, review }: RunInCase) => {
  const row = cellRow(paragraph("00000003", "cell"));
  return documentOf([
    paragraph("00000001", "first"),
    trailingWords === "kept"
      ? {
          ...paragraph("00000002", "second"),
          pPrMark: { kind: "del", info: { id: 5, ...OTHER } },
        }
      : goingWhole("00000002", "second", 4),
    ...Array.from({ length: going }, (_, index) =>
      goingWhole(`0000001${index}`, `going${index}`, 20 + 2 * index),
    ),
    tableOf(
      review === "none"
        ? row
        : {
            ...row,
            structuralChange: {
              type: review,
              info: { id: TABLE_REVIEW_ID, ...OTHER },
            },
          },
    ),
    paragraph("00000004", "after"),
  ]);
};

const leafTexts = (value: unknown): string[] => {
  if (Array.isArray(value)) return value.flatMap(leafTexts);
  if (typeof value !== "object" || value === null) return [];
  const text: unknown = Reflect.get(value, "text");
  if (Reflect.get(value, "type") === "text" && typeof text === "string")
    return [text];
  return Object.values(value).flatMap(leafTexts);
};

const resolved = (
  document: Document,
  revisionIds: readonly number[],
  decision: RevisionDecision,
) => {
  if (revisionIds.length === 0) return document;
  const applied = applyDocumentOps(document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds,
      decision,
    },
  ]);
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

const DECISIONS = [REVISION_DECISIONS.ACCEPT, REVISION_DECISIONS.REJECT];
const ORDERS = ["tableFirst", "restFirst"] as const;

describe("a tracked join past paragraphs a pending deletion takes whole", () => {
  // Accepting removes those paragraphs, so the join runs into what stands
  // after them: it is decided as if they were not there.
  test.each(SHAPES)("is decided as without them: %o", (shape) => {
    const verdict = (going: (typeof GOING)[number]) => {
      const joined = joinIn(runInDocument({ ...shape, going }));
      return joined.isErr() ? joined.error.reason : "applied";
    };
    const baseline = verdict(0);
    expect(GOING.map(verdict)).toEqual(GOING.map(() => baseline));
  });

  test.each(RUN_IN_CASES)(
    "keeps every word on each decision, in either order: %o",
    (shape) => {
      const joined = joinIn(runInDocument(shape));
      if (joined.isErr()) return;
      const { document } = joined.value;
      const tableIds = shape.review === "none" ? [] : [TABLE_REVIEW_ID];
      const others = storyRevisionIds(document).filter(
        (id) => !tableIds.includes(id),
      );
      for (const table of DECISIONS)
        for (const rest of DECISIONS)
          for (const order of ORDERS) {
            const final =
              order === "tableFirst"
                ? resolved(resolved(document, tableIds, table), others, rest)
                : resolved(resolved(document, others, rest), tableIds, table);
            const accepting = rest === REVISION_DECISIONS.ACCEPT;
            const cellGoes =
              (shape.review === "tableRowInsertion" &&
                table === REVISION_DECISIONS.REJECT) ||
              (shape.review === "tableRowDeletion" &&
                table === REVISION_DECISIONS.ACCEPT);
            expect({
              table,
              rest,
              order,
              text: leafTexts(final.package.document.content).join(""),
            }).toEqual({
              table,
              rest,
              order,
              text: [
                "first",
                ...(accepting && shape.trailingWords === "deleted"
                  ? []
                  : ["second"]),
                ...(accepting
                  ? []
                  : Array.from(
                      { length: shape.going },
                      (_, index) => `going${index}`,
                    )),
                ...(cellGoes ? [] : ["cell"]),
                "after",
              ].join(""),
            });
          }
    },
  );
});
