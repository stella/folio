import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { parseStyleDefinitions } from "../../docx/styleParser";
import type { TableBlock } from "../../layout-engine/types";
import { fromProseDoc } from "../../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import type {
  Document,
  TableCell,
  TableCellFormatting,
} from "../../types/document";
import { toFlowBlocks } from "./toFlowBlocks";

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const tableStyle = (
  styleId: string,
  wholeTable: string | undefined,
  firstRow: string | undefined,
) =>
  `<w:style w:type="table" w:styleId="${styleId}"><w:name w:val="${styleId}"/>` +
  (wholeTable === undefined
    ? ""
    : `<w:tcPr><w:vAlign w:val="${wholeTable}"/></w:tcPr>`) +
  (firstRow === undefined
    ? ""
    : `<w:tblStylePr w:type="firstRow"><w:tcPr><w:vAlign w:val="${firstRow}"/></w:tcPr></w:tblStylePr>`) +
  "</w:style>";

const STYLES_XML =
  `<w:styles ${W}>` +
  tableStyle("Centered", "center", undefined) +
  tableStyle("HeaderBottom", undefined, "bottom") +
  tableStyle("CenteredOverHeaderTop", "center", "top") +
  tableStyle("TopUnderHeaderCenter", "top", "center") +
  "</w:styles>";

const cell = (formatting?: TableCellFormatting): TableCell => ({
  type: "tableCell",
  ...(formatting === undefined ? {} : { formatting }),
  content: [
    {
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "text", text: "A" }] }],
    },
  ],
});

/** Two rows of two cells; the second cell of each row states `w:vAlign="top"`. */
const documentWithStyle = (styleId: string): Document => {
  const row = () => ({
    type: "tableRow" as const,
    cells: [cell(), cell({ verticalAlign: "top" })],
  });
  const styles = parseStyleDefinitions(STYLES_XML, null);
  return {
    package: {
      styles,
      document: {
        content: [
          {
            type: "table",
            formatting: {
              styleId,
              look: { firstRow: true, noHBand: true, noVBand: true },
            },
            rows: [row(), row()],
          },
          { type: "paragraph", content: [] },
        ],
      },
    },
  };
};

/** The editor document, resolved against the fixture's own styles part. */
const proseDocOf = (document: Document) => {
  const { styles } = document.package;
  if (styles === undefined) return panic("Expected a styles part");
  return toProseDoc(document, { styles });
};

const tableBlock = (document: Document): TableBlock => {
  const block = toFlowBlocks(proseDocOf(document)).find(
    (candidate) => candidate.kind === "table",
  );
  if (block?.kind !== "table") return panic("Expected a table block");
  return block;
};

const alignments = (styleId: string) =>
  tableBlock(documentWithStyle(styleId)).rows.map((row) =>
    row.cells.map((tableCell) => tableCell.verticalAlign),
  );

describe("cell vertical alignment from the table style", () => {
  test("a whole-table w:tcPr/w:vAlign aligns every cell that states none", () => {
    expect(alignments("Centered")).toEqual([
      ["center", "top"],
      ["center", "top"],
    ]);
  });

  test("a conditional w:tblStylePr/w:tcPr/w:vAlign aligns the cells it covers", () => {
    expect(alignments("HeaderBottom")).toEqual([
      ["bottom", "top"],
      [undefined, "top"],
    ]);
  });

  test("a whole-table center holds against a conditional alignment", () => {
    expect(alignments("CenteredOverHeaderTop")).toEqual([
      ["center", "top"],
      ["center", "top"],
    ]);
  });

  test("a conditional alignment overrides a whole-table top", () => {
    expect(alignments("TopUnderHeaderCenter")).toEqual([
      ["center", "top"],
      ["top", "top"],
    ]);
  });

  test("a style alignment stays the style's on save", () => {
    const source = documentWithStyle("Centered");
    const saved = fromProseDoc(proseDocOf(source), source, {
      stylesheetSource: { type: "package" },
    });
    const table = saved.package.document.content.at(0);
    if (table?.type !== "table") return panic("The table did not save.");

    for (const savedRow of table.rows) {
      expect(savedRow.cells[0]?.formatting?.verticalAlign).toBeUndefined();
      expect(savedRow.cells[1]?.formatting?.verticalAlign).toBe("top");
    }
  });
});
