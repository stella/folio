/**
 * A table whose rows carry tracked insertions and deletions keeps its table
 * structure through accept-all and reject-all, whatever its cells hold:
 * inline revisions, paragraph and run property changes, bookmarks and
 * footnote references. Each tracked row carries its marker in `w:trPr` and
 * a matching mark on every run and paragraph mark of its cells.
 */

import { describe, expect, test } from "bun:test";

import {
  buildTablePackage,
  cellXml,
  documentXmlOf,
  FOOTNOTE_REFERENCE,
  run,
  tableGrids,
  twoColumnTable,
} from "../__tests__/twoColumnTablePackage";
import { FolioDocxReviewer } from "./headless";

let nextId = 100;
const rev = (): string =>
  `w:id="${nextId++}" w:author="Reviewer" w:date="2026-01-02T03:04:05Z"`;

const insRun = (text: string): string =>
  `<w:ins ${rev()}><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:ins>`;
const delRun = (text: string): string =>
  `<w:del ${rev()}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;

type RowKind = "plain" | "inserted" | "deleted";

/** One term | definition row, Word-shaped for its row revision kind. */
const rowXml = (index: number, kind: RowKind): string => {
  const term = `Term ${index}`;
  const definition = `Definition ${index}`;
  if (kind !== "plain") {
    const mark = kind === "inserted" ? "ins" : "del";
    const content = kind === "inserted" ? insRun : delRun;
    const cell = (text: string) =>
      cellXml(
        `<w:p><w:pPr><w:rPr><w:${mark} ${rev()}/></w:rPr></w:pPr>${content(text)}</w:p>`,
      );
    return `<w:tr><w:trPr><w:cantSplit/><w:${mark} ${rev()}/></w:trPr>${cell(term)}${cell(definition)}</w:tr>`;
  }
  // A plain row still carries in-cell revisions, a bookmark, property
  // changes and, on one row, a footnote reference.
  const termCell =
    `<w:p><w:pPr><w:jc w:val="left"/><w:pPrChange ${rev()}><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr>` +
    `<w:bookmarkStart w:id="${index}" w:name="_Ref${index}"/>` +
    `<w:r><w:rPr><w:b/><w:rPrChange ${rev()}><w:rPr/></w:rPrChange></w:rPr><w:t>${term}</w:t></w:r>` +
    `<w:bookmarkEnd w:id="${index}"/></w:p>`;
  const definitionCell = `<w:p>${run(`${definition} `)}${insRun("added")}${delRun("removed")}${index === 3 ? FOOTNOTE_REFERENCE : ""}</w:p>`;
  return `<w:tr>${cellXml(termCell)}${cellXml(definitionCell)}</w:tr>`;
};

const KINDS: readonly RowKind[] = [
  "plain",
  "inserted",
  "plain",
  "plain",
  "deleted",
  "plain",
  "inserted",
  "plain",
  "deleted",
  "plain",
];

const PLAIN_TABLE = [0, 1, 2].map((index) => [
  `Party ${index}`,
  `Role ${index}`,
]);

const body = (): string =>
  `<w:p>${run("Definitions")}</w:p>` +
  twoColumnTable(KINDS.map((kind, index) => rowXml(index, kind))) +
  `<w:p>${run("Parties")}</w:p>` +
  twoColumnTable(
    PLAIN_TABLE.map(
      (cells) =>
        `<w:tr>${cells.map((text) => cellXml(`<w:p>${run(text)}</w:p>`)).join("")}</w:tr>`,
    ),
  ) +
  "<w:p/>";

const resolveAll = async (
  action: "accept" | "reject",
): Promise<{ xml: string; tables: string[][][] }> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await buildTablePackage(body()),
    { author: "Editor" },
  );
  const resolution =
    action === "accept" ? reviewer.acceptAll() : reviewer.rejectAll();
  expect(resolution.resolved).toBeGreaterThan(0);
  expect(reviewer.getChanges()).toEqual([]);
  const xml = await documentXmlOf(await reviewer.toBuffer());
  return { xml, tables: tableGrids(xml) };
};

/** The tracked table's rows once every revision is resolved one way. */
const expectedRows = (kept: "inserted" | "deleted"): string[][] =>
  KINDS.flatMap((kind, index) => {
    if (kind !== "plain" && kind !== kept) return [];
    if (kind !== "plain") return [[`Term ${index}`, `Definition ${index}`]];
    const edit = kept === "inserted" ? "added" : "removed";
    return [[`Term ${index}`, `Definition ${index} ${edit}`]];
  });

describe("tracked table rows resolve inside their table", () => {
  test("accept-all keeps both tables and their inserted rows, and drops deleted rows", async () => {
    const { xml, tables } = await resolveAll("accept");
    expect(tables).toEqual([expectedRows("inserted"), PLAIN_TABLE]);
    expect(xml).not.toMatch(/<w:(ins|del|pPrChange|rPrChange)\b/);
    expect(xml).toContain('<w:tblStyle w:val="TableGrid"/>');
    expect(xml).toContain("<w:cantSplit/>");
    expect(xml).toContain('<w:footnoteReference w:id="1"/>');
    expect(xml).toContain('w:name="_Ref3"');
  });

  test("reject-all keeps both tables and their deleted rows, and drops inserted rows", async () => {
    const { xml, tables } = await resolveAll("reject");
    expect(tables).toEqual([expectedRows("deleted"), PLAIN_TABLE]);
    expect(xml).not.toMatch(/<w:(ins|del|pPrChange|rPrChange)\b/);
    expect(xml).toContain('<w:tblStyle w:val="TableGrid"/>');
    expect(xml).toContain('<w:footnoteReference w:id="1"/>');
  });
});
