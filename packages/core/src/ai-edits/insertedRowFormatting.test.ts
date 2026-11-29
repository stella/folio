/**
 * A row inserted into an existing table looks like the row beside it.
 *
 * `insertTableRow` describes its content as cell texts, and those texts land
 * in a table that already has a look: per-cell widths, borders, shading and
 * vertical alignment in `w:tcPr`, paragraphs in the table's own style, and
 * runs formatted per column (a bold term beside a plain definition). A row
 * built from nothing shows in the document defaults instead, beside rows that
 * do not, so the new row takes each column's formatting from its neighbour:
 * the row it follows, else the one it precedes.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

const STYLE = `<w:style w:type="paragraph" w:customStyle="1" w:styleId="TermText"><w:name w:val="Term Text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="60"/></w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:style>`;

const cellXml = ({
  width,
  text,
  bold,
}: {
  width: number;
  text: string;
  bold: boolean;
}) =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/><w:vAlign w:val="center"/></w:tcPr>` +
  `<w:p><w:pPr><w:pStyle w:val="TermText"/><w:jc w:val="both"/></w:pPr>` +
  `<w:r><w:rPr>${bold ? "<w:b/>" : ""}<w:sz w:val="18"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;

const rowXml = (term: string, definition: string) =>
  `<w:tr>${cellXml({ width: 2400, text: term, bold: true })}${cellXml({ width: 6600, text: definition, bold: false })}</w:tr>`;

const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="6600"/></w:tblGrid>${rowXml("Agreement", "This agreement.")}${rowXml("Party", "Each party to it.")}</w:tbl>`;

const definitionsDocx = async (table = TABLE): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(
    await createDocx(fromMarkdown("Before the table.")),
  );
  const documentXml = (await zip.entry("word/document.xml")?.text()) ?? "";
  zip.set(
    "word/document.xml",
    documentXml.replace(/<w:sectPr/u, `${table}<w:p/><w:sectPr`),
  );
  const stylesXml = (await zip.entry("word/styles.xml")?.text()) ?? "";
  zip.set(
    "word/styles.xml",
    stylesXml.replace("</w:styles>", `${STYLE}</w:styles>`),
  );
  return (await zip.generate()).slice().buffer;
};

const savedRows = async (reviewer: FolioDocxReviewer): Promise<string[]> => {
  const zip = await ZipArchive.read(await reviewer.toBuffer());
  const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
  return xml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/gu) ?? [];
};

const savedCells = (row: string): string[] =>
  row.match(/<w:tc>[\s\S]*?<\/w:tc>/gu) ?? [];

const MODES = ["tracked-changes", "direct"] as const;

const insertRow = async (
  table: string,
  mode: (typeof MODES)[number],
  cellTexts: string[],
) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await definitionsDocx(table),
    { author: "Editor", session: "canonical" },
  );
  const anchor = reviewer
    .snapshot()
    .blocks.find(({ text }) => text === "Party");
  if (anchor === undefined) throw new Error("no anchor block");
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [
        { id: "row", type: "insertTableRow", blockId: anchor.id, cellTexts },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
  return savedRows(reviewer);
};

describe("a row inserted into a formatted table", () => {
  for (const mode of MODES) {
    for (const position of ["after", "before"] as const) {
      test(`takes its neighbour's cell, paragraph and run formatting (${mode}, ${position})`, async () => {
        const reviewer = await FolioDocxReviewer.fromBuffer(
          await definitionsDocx(),
          { author: "Editor", session: "canonical" },
        );
        const anchor = reviewer
          .snapshot()
          .blocks.find(({ text }) => text === "Party");
        if (anchor === undefined) throw new Error("no anchor block");
        const operation: FolioDocumentOperation = {
          id: "row",
          type: "insertTableRow",
          blockId: anchor.id,
          position,
          cellTexts: ["Term", "Its meaning."],
        };
        const result = reviewer.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode,
            operations: [operation],
          },
          { undefinedReferences: "refuse" },
        );
        expect(result.skipped).toEqual([]);

        const rows = await savedRows(reviewer);
        expect(rows).toHaveLength(3);
        const inserted = rows[position === "after" ? 2 : 1] ?? "";
        expect(inserted).toContain("Its meaning.");
        if (mode === "tracked-changes") {
          expect(inserted).toMatch(/<w:trPr>[\s\S]*<w:ins /u);
        }
        const [term = "", definition = ""] = savedCells(inserted);
        for (const [cell, width] of [
          [term, 2400],
          [definition, 6600],
        ] as const) {
          expect(cell).toContain(`<w:tcW w:w="${width}" w:type="dxa"/>`);
          expect(cell).toContain('w:fill="EEEEEE"');
          expect(cell).toContain('<w:vAlign w:val="center"/>');
          expect(cell).toContain('<w:pStyle w:val="TermText"/>');
          expect(cell).toContain('<w:jc w:val="both"/>');
          expect(cell).toContain('<w:sz w:val="18"/>');
          // The font is the style's: the new run does not restate it.
          expect(cell).not.toContain("<w:rFonts");
        }
        expect(term).toMatch(/<w:b\/>[\s\S]*Term/u);
        expect(definition).not.toContain("<w:b/>");
      });
    }
  }
});

describe("the cells of an inserted row", () => {
  for (const mode of MODES) {
    test(`give every paragraph of a multi-line text the column's look (${mode})`, async () => {
      const rows = await insertRow(TABLE, mode, ["Term", "First.\nSecond."]);
      const [, definition = ""] = savedCells(rows[2] ?? "");
      const paragraphs = definition.match(/<w:p[\s>][\s\S]*?<\/w:p>/gu) ?? [];
      expect(paragraphs).toHaveLength(2);
      for (const paragraph of paragraphs) {
        expect(paragraph).toContain('<w:pStyle w:val="TermText"/>');
        expect(paragraph).toContain('<w:sz w:val="18"/>');
      }
    });

    test(`stay formatted when no text is given (${mode})`, async () => {
      const rows = await insertRow(TABLE, mode, []);
      for (const [cell, width] of savedCells(rows[2] ?? "").map(
        (each, index) => [each, index === 0 ? 2400 : 6600] as const,
      )) {
        expect(cell).toContain(`<w:tcW w:w="${width}" w:type="dxa"/>`);
        expect(cell).toContain('<w:pStyle w:val="TermText"/>');
      }
    });

    test(`under a merged neighbour take one column each, without the span's width (${mode})`, async () => {
      const merged =
        `<w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/><w:gridSpan w:val="2"/><w:vAlign w:val="center"/></w:tcPr>` +
        `<w:p><w:pPr><w:pStyle w:val="TermText"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>Party</w:t></w:r></w:p></w:tc></w:tr>`;
      const table = TABLE.replace(
        /<w:tr>(?:(?!<w:tr>)[\s\S])*?Party[\s\S]*?<\/w:tr>/u,
        merged,
      );
      const rows = await insertRow(table, mode, ["Left", "Right"]);
      const cells = savedCells(rows[2] ?? "");
      expect(cells).toHaveLength(2);
      for (const cell of cells) {
        expect(cell).not.toContain("<w:gridSpan");
        expect(cell).not.toContain('w:w="9000"');
        expect(cell).toContain('<w:vAlign w:val="center"/>');
        expect(cell).toContain('<w:pStyle w:val="TermText"/>');
        expect(cell).toContain("<w:i/>");
      }
    });
  }
});
