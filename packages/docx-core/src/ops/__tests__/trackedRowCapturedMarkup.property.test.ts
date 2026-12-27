/**
 * A suggested insertion or deletion of table rows records the words of every
 * cell, whatever captured markup stands beside them. A mark that shows
 * nothing, such as a spelling mark, changes neither what is recorded nor what
 * accepting and rejecting give back.
 */
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../test/arbitraryValue";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  PreservedInline,
  Run,
  Table,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import { childNodes, type InlineNode } from "../leaves";
import {
  type DeleteRowOp,
  type DeleteTableOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InsertRowOp,
  type InsertTableOp,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const NUM_RUNS = 300;

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});
const captured = (xml: string, text = ""): PreservedInline => ({
  type: "preservedInline",
  xml,
  text,
});
const mark = captured('<w:proofErr w:type="spellStart"/>');

/** Paragraph content by name, each with a word unless it is a bare mark. */
const PIECES = {
  words: () => [run("words")],
  spelling: () => [
    mark,
    run("whole"),
    captured('<w:proofErr w:type="spellEnd"/>'),
  ],
  permission: () => [
    captured('<w:permStart w:id="7" w:edGrp="everyone"/>'),
    run("allowed"),
    captured('<w:permEnd w:id="7"/>'),
  ],
  loneMark: () => [mark],
  foreignMark: () => [captured('<x:mark xmlns:x="urn:example"/>')],
  pageBreakMark: () => [
    {
      type: "run",
      content: [
        { type: "preservedXml", xml: "<w:lastRenderedPageBreak/>", text: "" },
        { type: "text", text: "after" },
      ],
    },
  ],
  ruby: () => [
    {
      type: "run",
      content: [
        {
          type: "preservedXml",
          xml: "<w:ruby><w:rt><w:r><w:t>a</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r></w:rubyBase></w:ruby>",
          text: "base",
        },
      ],
    },
  ],
  control: () => [
    {
      type: "inlineSdt",
      properties: { sdtType: "richText" },
      content: [mark, run("held")],
    },
  ],
  link: () => [
    {
      type: "hyperlink",
      href: "https://example.com/",
      children: [run("link"), mark],
    },
  ],
  capturedRun: () => [captured("<w:r><w:t>kept</w:t></w:r>", "kept")],
} as const satisfies Record<string, () => ParagraphContent[]>;
type PieceName = keyof typeof PIECES;
const isPieceName = (name: string): name is PieceName =>
  Object.hasOwn(PIECES, name);
const PIECE_NAMES = Object.keys(PIECES).filter(isPieceName);

/** Captured content whose words a deletion cannot respell where they stand. */
const UNSPELLABLE = {
  "drawing under a prefix of its own": captured(
    '<w:r><q:drawing xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>inside</w:t></w:r></w:p></q:drawing></w:r>',
    "inside",
  ),
  wrapper: captured(
    '<w:customXml w:element="clause"><w:r><w:t>inside</w:t></w:r></w:customXml>',
    "inside",
  ),
  link: captured(
    '<w:customXml w:element="clause"><w:hyperlink w:anchor="a"><w:r><w:t>inside</w:t></w:r></w:hyperlink></w:customXml>',
    "inside",
  ),
  field: captured(
    '<w:fldSimple w:instr=" AUTHOR "><w:sdt><w:sdtContent><w:r><w:t>inside</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple>',
    "inside",
  ),
} as const;

const id = (value: number) => value.toString(16).toUpperCase().padStart(8, "0");
const paragraph = (value: number, content: ParagraphContent[]): Paragraph => ({
  type: "paragraph",
  paraId: id(value),
  content,
});
const documentOf = (content: BlockContent[]): Document => ({
  package: { document: { content } },
});
const revision = { id: 1000, author: "Reviewer", date: "2026-05-06T07:08:09Z" };
const newIds = {
  revision: Array.from({ length: 256 }, (_value, index) => 1001 + index),
};

/** Rows of cells of paragraphs, each paragraph the names of its pieces. */
type Shape = PieceName[][][][];
const shapes: fc.Arbitrary<Shape> = fc.array(
  fc.array(
    fc.array(fc.array(fc.constantFrom(...PIECE_NAMES), { maxLength: 4 }), {
      minLength: 1,
      maxLength: 2,
    }),
    { minLength: 2, maxLength: 2 },
  ),
  { minLength: 2, maxLength: 3 },
);
const tableOf = (shape: ArbitraryValue<typeof shapes>): Table => ({
  type: "table",
  columnWidths: [2000, 2000],
  rows: shape.map((cells, row) => ({
    type: "tableRow",
    cells: cells.map((paragraphs, cell) => ({
      type: "tableCell",
      content: paragraphs.map((pieces, index) =>
        paragraph(
          0x100 + row * 16 + cell * 4 + index,
          pieces.flatMap((name): ParagraphContent[] => PIECES[name]()),
        ),
      ),
    })),
  })),
});
const following = paragraph(2, [run("After")]);

const applied = (document: Document, op: DocumentOp) => {
  const result = applyDocumentOp(document, op);
  if (result.isErr()) throw result.error;
  expect(contractViolation(result.value.document)).toBeUndefined();
  const undone = applyDocumentOps(result.value.document, result.value.inverse);
  if (undone.isErr()) throw undone.error;
  expect(undone.value.document).toStrictEqual(document);
  return result.value;
};
const resolved = (
  document: Document,
  revisionIds: readonly number[],
  decision: RevisionDecision,
) =>
  applied(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds,
    decision,
  }).document;

/** The words outside a record of the kind, a move's source included, in reading order. */
const wordsOutside = (
  nodes: readonly InlineNode[],
  kind: "insertion" | "deletion",
): string[] =>
  nodes.flatMap((node) => {
    if (node.type === kind || (kind === "deletion" && node.type === "moveFrom"))
      return [];
    if (
      node.type === "text" ||
      node.type === "preservedInline" ||
      node.type === "preservedXml"
    )
      return node.text === "" ? [] : [node.text];
    return wordsOutside(childNodes(node) ?? [], kind);
  });
/** The words of the rows carrying a change of the kind that stand outside a record. */
const unrecordedWords = (
  document: Document,
  kind: "insertion" | "deletion",
): string[] =>
  document.package.document.content
    .flatMap((block) => (block.type === "table" ? block.rows : []))
    .filter(
      (row) =>
        row.structuralChange?.type ===
        (kind === "insertion" ? "tableRowInsertion" : "tableRowDeletion"),
    )
    .flatMap((row) => row.cells)
    .flatMap((cell) => cell.content)
    .flatMap((block) =>
      block.type === "paragraph" ? wordsOutside(block.content, kind) : [],
    );

const EDITS = ["deleteRow", "deleteTable", "insertRow", "insertTable"] as const;
type Edit = (typeof EDITS)[number];
const editOf = (
  edit: Edit,
  table: Table,
): {
  before: Document;
  op: DeleteRowOp | DeleteTableOp | InsertRowOp | InsertTableOp;
  kind: "insertion" | "deletion";
} => {
  const first = table.rows.at(0);
  if (first === undefined) throw new Error("The table has a row.");
  const story = OP_STORIES.MAIN;
  switch (edit) {
    case "deleteRow":
      return {
        before: documentOf([table, following]),
        op: { type: DOCUMENT_OP_TYPES.DELETE_ROW, story, blockId: id(0x100) },
        kind: "deletion",
      };
    case "deleteTable":
      return {
        before: documentOf([table, following]),
        op: { type: DOCUMENT_OP_TYPES.DELETE_TABLE, story, blockId: id(0x100) },
        kind: "deletion",
      };
    case "insertRow":
      return {
        before: documentOf([
          { ...table, rows: table.rows.slice(1) },
          following,
        ]),
        op: {
          type: DOCUMENT_OP_TYPES.INSERT_ROW,
          story,
          blockId: id(0x110),
          at: 0,
          row: first,
        },
        kind: "insertion",
      };
    case "insertTable":
      return {
        before: documentOf([following]),
        op: {
          type: DOCUMENT_OP_TYPES.INSERT_TABLE,
          story,
          at: { type: "before", blockId: id(2) },
          table,
        },
        kind: "insertion",
      };
    default: {
      const unreachable: never = edit;
      return unreachable;
    }
  }
};
const suggested = (edit: Edit, table: Table) => {
  const { before, op, kind } = editOf(edit, table);
  const pending = applied(before, { ...op, revision, newIds });
  expect(
    resolved(pending.document, pending.revisions, REVISION_DECISIONS.ACCEPT),
  ).toStrictEqual(applied(before, op).document);
  expect(
    resolved(pending.document, pending.revisions, REVISION_DECISIONS.REJECT),
  ).toStrictEqual(before);
  return { document: pending.document, kind };
};

describe("captured markup in suggested rows", () => {
  test.each(EDITS)("%s records the words beside a spelling mark", (edit) => {
    const { document, kind } = suggested(
      edit,
      tableOf([
        [[["spelling"]], [["words", "spelling", "words"]]],
        [[["words"]], [["words"]]],
      ]),
    );
    expect(unrecordedWords(document, kind)).toEqual([]);
  });

  test(
    "every word is recorded, and accepting and rejecting are exact",
    async () => {
      await assertProperty(
        fc.property(shapes, fc.constantFrom(...EDITS), (shape, edit) => {
          const { document, kind } = suggested(edit, tableOf(shape));
          expect(unrecordedWords(document, kind)).toEqual([]);
        }),
        { id: "captured-markup-in-suggested-rows", numRuns: NUM_RUNS },
      );
    },
    propertyTestTimeout(60_000),
  );

  test.each(Object.entries(UNSPELLABLE))(
    "a paragraph holding a captured %s keeps its words where they are",
    (_name, item) => {
      const table = tableOf([
        [[["words"]], [["words"]]],
        [[["words"]], [["words"]]],
      ]);
      const cell = table.rows.at(0)?.cells.at(0);
      if (cell === undefined) throw new Error("The table has a cell.");
      cell.content = [paragraph(0x100, [run("before "), item])];
      const { document } = suggested("deleteRow", table);
      expect(unrecordedWords(document, "deletion")).toEqual([
        "before ",
        "inside",
      ]);
    },
  );

  test.each(["words the merge moves", "words under an earlier merge"] as const)(
    "a suggested merge records the row it closes: %s",
    (shape) => {
      const moves = shape === "words the merge moves";
      const table = tableOf([
        [[["words"]], [["words"]]],
        [moves ? [["spelling"]] : [[]], [["spelling"]]],
        [[["words"]], [["words"]]],
      ]);
      const [owner, continuation] = table.rows.map(({ cells }) => cells.at(1));
      if (owner === undefined || continuation === undefined)
        throw new Error("The table has a second column.");
      if (!moves) {
        owner.formatting = { vMerge: "restart" };
        continuation.formatting = { vMerge: "continue" };
      }
      const before = documentOf([table, following]);
      const op = {
        type: DOCUMENT_OP_TYPES.MERGE_CELLS,
        story: OP_STORIES.MAIN,
        blockId: id(0x100),
        top: 0,
        bottom: 2,
        left: 0,
        right: moves ? 2 : 1,
        newBlockIds: moves
          ? Array.from({ length: 4 }, (_value, index) => id(0x900 + index))
          : [],
      } satisfies DocumentOp;
      const pending = applied(before, { ...op, revision, newIds });
      const rows = pending.document.package.document.content.flatMap((block) =>
        block.type === "table" ? block.rows : [],
      );
      expect(rows.at(1)?.structuralChange?.type).toBe("tableRowDeletion");
      expect(unrecordedWords(pending.document, "deletion")).toEqual([]);
      expect(
        resolved(
          pending.document,
          pending.revisions,
          REVISION_DECISIONS.REJECT,
        ),
      ).toStrictEqual(before);
    },
  );
});
