/**
 * A paragraph insertion whose anchor sits in a table cell lands in that cell,
 * right beside the anchor, in every mode, nested tables included; rejecting it
 * gives the cell back. `tablePlacement: "besideTable"` puts it beside the
 * outermost table instead, which is how a paragraph goes before a table that
 * opens the body.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE,
  type FolioDocumentOperation,
} from "../document-operations";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIEditApplyMode } from "./types";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const paragraph = (text: string) =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cellOf = (content: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const cell = (...texts: string[]) => cellOf(texts.map(paragraph).join(""));
const table = (rows: readonly (readonly string[])[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4000"/>'.repeat(rows[0]?.length ?? 0)}</w:tblGrid>` +
  rows.map((row) => `<w:tr>${row.join("")}</w:tr>`).join("") +
  "</w:tbl>";

const DELETED = 'w:id="90" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"';

/** A one-row nested table whose row is a pending deletion. */
const DELETED_NESTED_TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr><w:trPr><w:del ${DELETED}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>` +
  `<w:p><w:pPr><w:rPr><w:del ${DELETED}/></w:rPr></w:pPr><w:del ${DELETED}><w:r><w:delText>Nested</w:delText></w:r></w:del></w:p>` +
  "</w:tc></w:tr></w:tbl>";

const docx = async (body: string): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MAIN}.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${HEAD}<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

/** Three rows of a term and its meaning; `nested` puts a table in "One"'s cell. */
const termsTable = (nested: "none" | "deleted" | "live") =>
  table(
    ["Zero", "One", "Two"].map((text) => {
      if (text !== "One" || nested === "none")
        return [cell(`Term ${text}`), cell(text)];
      const inner =
        nested === "deleted"
          ? DELETED_NESTED_TABLE
          : table([[cell("Inner first", "Inner last")]]);
      return [cell(`Term ${text}`), cellOf(`${inner}${paragraph(text)}`)];
    }),
  );

/** Each block's text and the cell holding it: table, row and cell, or `body`. */
const placesOf = (reviewer: FolioDocxReviewer): string[][] =>
  (reviewer.snapshotStory({ type: "main" })?.blocks ?? []).map((block) => [
    block.text,
    block.table === undefined
      ? "body"
      : `${block.table.tableIndex}:${block.table.rowIndex}:${block.table.cellIndex}`,
  ]);

const idIn = (reviewer: FolioDocxReviewer, text: string): string => {
  const block = reviewer
    .snapshotStory({ type: "main" })
    ?.blocks.find((candidate) => candidate.text === text);
  if (!block) throw new Error(`no block "${text}"`);
  return block.id;
};

type Insertion = Extract<
  FolioDocumentOperation,
  { type: "insertAfterBlock" | "insertBeforeBlock" }
>;

type ApplyOptions = {
  reviewer: FolioDocxReviewer;
  mode: FolioAIEditApplyMode;
  operations: readonly Insertion[];
};

const apply = ({ reviewer, mode, operations }: ApplyOptions) => {
  const story = { type: "main" } as const;
  const snapshot = reviewer.snapshotStory(story);
  if (!snapshot) throw new Error("no main story");
  return reviewer.applyDocumentOperationsToStory({
    story,
    snapshot,
    batch: {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [...operations],
    },
    undefinedReferences: "keep",
  });
};

const MODES = [
  "direct",
  "tracked-changes",
  "suggested",
] as const satisfies readonly FolioAIEditApplyMode[];

describe.each(MODES)("a paragraph anchored in a cell, %s", (mode) => {
  /**
   * Apply `operations` built against `body`, check the blocks read as
   * `expected`, and, for a tracked or suggested batch, that rejecting it
   * restores every cell.
   */
  const check = async (
    body: string,
    operations: (reviewer: FolioDocxReviewer) => Insertion[],
    expected: string[][],
  ) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(await docx(body));
    const before = placesOf(reviewer);
    const result = apply({ reviewer, mode, operations: operations(reviewer) });
    expect(result.skipped).toEqual([]);
    expect(placesOf(reviewer)).toEqual(expected);
    if (mode === "direct") return;
    reviewer.rejectAll();
    expect(placesOf(reviewer)).toEqual(before);
  };

  test("lands right after the anchor, the last paragraph of its cell", () =>
    check(
      `${paragraph("Before table.")}${table([[cell("Term"), cell("means the goods.")]])}${paragraph("After table.")}`,
      (reviewer) => [
        {
          id: "after",
          type: "insertAfterBlock",
          blockId: idIn(reviewer, "means the goods."),
          text: "Second definition paragraph.",
        },
      ],
      [
        ["Before table.", "body"],
        ["Term", "0:0:0"],
        ["means the goods.", "0:0:1"],
        ["Second definition paragraph.", "0:0:1"],
        ["After table.", "body"],
      ],
    ));

  test("lands right before the anchor, between two paragraphs of its cell", () =>
    check(
      `${table([[cell("Seller", "Buyer")]])}${paragraph("End.")}`,
      (reviewer) => [
        {
          id: "before",
          type: "insertBeforeBlock",
          blockId: idIn(reviewer, "Buyer"),
          text: "Agent",
        },
      ],
      [
        ["Seller", "0:0:0"],
        ["Agent", "0:0:0"],
        ["Buyer", "0:0:0"],
        ["End.", "body"],
      ],
    ));

  test("stays in a nested table's cell, after and before its anchor", () =>
    check(
      `${termsTable("live")}${paragraph("End.")}`,
      (reviewer) => [
        {
          id: "after",
          type: "insertAfterBlock",
          blockId: idIn(reviewer, "Inner last"),
          text: "Inner added last",
        },
        {
          id: "before",
          type: "insertBeforeBlock",
          blockId: idIn(reviewer, "Inner first"),
          text: "Inner added first",
        },
      ],
      [
        ["Term Zero", "0:0:0"],
        ["Zero", "0:0:1"],
        ["Term One", "0:1:0"],
        ["Inner added first", "1:0:0"],
        ["Inner first", "1:0:0"],
        ["Inner last", "1:0:0"],
        ["Inner added last", "1:0:0"],
        ["One", "0:1:1"],
        ["Term Two", "0:2:0"],
        ["Two", "0:2:1"],
        ["End.", "body"],
      ],
    ));

  test.each([
    ["in order", ["zero", "one"]],
    ["reversed", ["one", "zero"]],
  ] as const)("two cells gaining a paragraph each keep them, %s", (_, order) =>
    check(
      `${termsTable("none")}${paragraph("End.")}`,
      (reviewer) => {
        const operations = {
          zero: {
            id: "zero",
            type: "insertAfterBlock",
            blockId: idIn(reviewer, "Zero"),
            text: "(a) Zero limb",
          },
          one: {
            id: "one",
            type: "insertBeforeBlock",
            blockId: idIn(reviewer, "One"),
            text: "(a) One lead",
          },
        } as const;
        return order.map((key) => operations[key]);
      },
      [
        ["Term Zero", "0:0:0"],
        ["Zero", "0:0:1"],
        ["(a) Zero limb", "0:0:1"],
        ["Term One", "0:1:0"],
        ["(a) One lead", "0:1:1"],
        ["One", "0:1:1"],
        ["Term Two", "0:2:0"],
        ["Two", "0:2:1"],
        ["End.", "body"],
      ],
    ),
  );

  test("goes beside the outermost table when asked, before a table that opens the body", () =>
    check(
      `${termsTable("live")}${paragraph("End.")}`,
      (reviewer) => [
        {
          id: "title",
          type: "insertBeforeBlock",
          blockId: idIn(reviewer, "Term Zero"),
          text: "Title.",
          tablePlacement: "besideTable",
        },
        {
          id: "closing",
          type: "insertAfterBlock",
          blockId: idIn(reviewer, "Inner first"),
          text: "Closing.",
          tablePlacement: "besideTable",
        },
      ],
      [
        ["Title.", "body"],
        ["Term Zero", "0:0:0"],
        ["Zero", "0:0:1"],
        ["Term One", "0:1:0"],
        ["Inner first", "1:0:0"],
        ["Inner last", "1:0:0"],
        ["One", "0:1:1"],
        ["Term Two", "0:2:0"],
        ["Two", "0:2:1"],
        ["Closing.", "body"],
        ["End.", "body"],
      ],
    ));
});

test("insertions before a paragraph after a pending-deleted nested table stay in the cell", async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await docx(`${termsTable("deleted")}${paragraph("End.")}`),
  );
  const blockId = idIn(reviewer, "One");
  const result = apply({
    reviewer,
    mode: "tracked-changes",
    operations: [
      { id: "first", type: "insertBeforeBlock", blockId, text: "(a) First" },
      { id: "second", type: "insertBeforeBlock", blockId, text: "(b) Second" },
    ],
  });
  expect(result.skipped).toEqual([]);
  reviewer.acceptAll();
  expect(placesOf(reviewer)).toEqual([
    ["Term Zero", "0:0:0"],
    ["Zero", "0:0:1"],
    ["Term One", "0:1:0"],
    ["(a) First", "0:1:1"],
    ["(b) Second", "0:1:1"],
    ["One", "0:1:1"],
    ["Term Two", "0:2:0"],
    ["Two", "0:2:1"],
    ["End.", "body"],
  ]);
});

/** A body table whose middle row, "Term One | One", is pending deletion. */
const DELETED_ROW_TABLE = table([
  [cell("Term Zero"), cell("Zero")],
  [
    `<w:trPr><w:del ${DELETED}/></w:trPr>` +
      [`Term One`, "One"]
        .map((text) =>
          cellOf(
            `<w:p><w:pPr><w:rPr><w:del ${DELETED}/></w:rPr></w:pPr><w:del ${DELETED}><w:r><w:delText>${text}</w:delText></w:r></w:del></w:p>`,
          ),
        )
        .join(""),
  ],
  [cell("Term Two"), cell("Two")],
]);

// Accepting the row's deletion takes away what its cells hold, a paragraph
// put there included, so the place the insertion asks for cannot outlast
// review: it is refused, as text written there is, and the paragraph can go
// beside the table instead.
describe.each(MODES)(
  "a paragraph anchored in a row pending deletion, %s",
  (mode) => {
    for (const type of ["insertBeforeBlock", "insertAfterBlock"] as const) {
      test(`${type} in the cell is refused`, async () => {
        const reviewer = await FolioDocxReviewer.fromBuffer(
          await docx(`${DELETED_ROW_TABLE}${paragraph("End.")}`),
        );
        const before = placesOf(reviewer);
        const blockId = reviewer
          .snapshotStory({ type: "main" })
          ?.blocks.find((block) => block.table?.rowIndex === 1)?.id;
        if (blockId === undefined) throw new Error("no deleted row");
        const result = apply({
          reviewer,
          mode,
          operations: [{ id: "in", type, blockId, text: "Added" }],
        });
        expect(result.skipped.map(({ id, reason }) => [id, reason])).toEqual([
          ["in", "pendingDeletion"],
        ]);
        expect(placesOf(reviewer)).toEqual(before);
      });

      test(`${type} beside the table applies and outlasts acceptance`, async () => {
        const reviewer = await FolioDocxReviewer.fromBuffer(
          await docx(`${DELETED_ROW_TABLE}${paragraph("End.")}`),
        );
        const blockId = reviewer
          .snapshotStory({ type: "main" })
          ?.blocks.find((block) => block.table?.rowIndex === 1)?.id;
        if (blockId === undefined) throw new Error("no deleted row");
        const result = apply({
          reviewer,
          mode,
          operations: [
            {
              id: "beside",
              type,
              blockId,
              text: "Added",
              tablePlacement: "besideTable",
            },
          ],
        });
        expect(result.skipped).toEqual([]);
        reviewer.acceptAll();
        const texts = placesOf(reviewer).map(([text]) => text);
        expect(texts).toContain("Added");
        expect(texts).not.toContain("One");
      });
    }
  },
);

// A host reads the keys each operation accepts at runtime, which is how it
// tells a build that keeps cell-anchored paragraphs in the cell.
test("both paragraph insertions list tablePlacement among their keys", () => {
  expect(FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE.insertAfterBlock).toContain(
    "tablePlacement",
  );
  expect(FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE.insertBeforeBlock).toContain(
    "tablePlacement",
  );
  expect(FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE.insertTable).not.toContain(
    "tablePlacement",
  );
});
