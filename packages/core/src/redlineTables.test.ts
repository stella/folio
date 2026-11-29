/**
 * A redline of two versions of a document keeps its tables as tables. The
 * revision removes some rows of a long two-column table, adds others in
 * their place (the row count stays the same), edits text inside cells,
 * including cells of several paragraphs, and adds a table of its own. The
 * redline must carry the added and removed rows as tracked row insertions
 * and deletions in place, keep the cell edits inside their cells, and resolve
 * to each version exactly, with no cell text out in the body.
 */

import { describe, expect, test } from "bun:test";

import {
  bodyParagraphTexts,
  buildTablePackage,
  cellXml,
  documentXmlOf,
  FOOTNOTE_REFERENCE,
  run,
  tableGrids,
  twoColumnTable,
} from "./__tests__/twoColumnTablePackage";
import { FolioDocxReviewer } from "./ai-edits/headless";
import { generateRedlineDocx } from "./redline";

type Row = { term: string; limbs: readonly string[]; note?: boolean };

const ROW_COUNT = 24;
const REMOVED = new Set([5, 14]);

const baseRows = (): Row[] =>
  Array.from({ length: ROW_COUNT }, (_, index) => ({
    term: `Term ${index}`,
    limbs:
      index % 4 === 1
        ? [
            `means the matter described in item ${index}:`,
            `(a) the first limb of item ${index};`,
            `(b) the second limb of item ${index}.`,
          ]
        : [`means the matter described in item ${index}.`],
    ...(index === 3 && { note: true }),
  }));

const withCellEdits = (row: Row, index: number): Row => {
  if (index === 7) {
    return { ...row, limbs: [`means the matter amended in item ${index}.`] };
  }
  if (index === 9) {
    return {
      ...row,
      limbs: row.limbs.map((limb) =>
        limb.replace("second limb", "revised second limb"),
      ),
    };
  }
  return row;
};

const revisedRows = (): Row[] =>
  baseRows().flatMap((row, index): Row[] => {
    if (REMOVED.has(index)) return [];
    const edited = withCellEdits(row, index);
    const added: Row = {
      term: `Added term ${index}`,
      limbs: [`means the added matter after item ${index}.`],
    };
    return index === 2 || index === 18 ? [edited, added] : [edited];
  });

const rowXml = ({ term, limbs, note }: Row): string =>
  "<w:tr>" +
  cellXml(`<w:p>${run(term, true)}</w:p>`) +
  cellXml(
    limbs
      .map(
        (limb, index) =>
          `<w:p>${run(limb)}${note === true && index === 0 ? FOOTNOTE_REFERENCE : ""}</w:p>`,
      )
      .join(""),
  ) +
  "</w:tr>";

const partiesTable = twoColumnTable(
  ["Party A", "Party B"].map(
    (party) =>
      `<w:tr>${cellXml(`<w:p>${run(party)}</w:p>`)}${cellXml(`<w:p>${run("Role")}</w:p>`)}</w:tr>`,
  ),
);

const scheduleTable = twoColumnTable(
  [1, 2, 3].map(
    (index) =>
      `<w:tr>${cellXml(`<w:p>${run(`Milestone ${index}`, true)}</w:p>`)}${cellXml(`<w:p>${run(`Due in week ${index}`)}</w:p>`)}</w:tr>`,
  ),
);

const documentBody = (rows: readonly Row[], schedule: boolean): string =>
  `<w:p>${run("Definitions")}</w:p>` +
  twoColumnTable(rows.map(rowXml)) +
  `<w:p>${run("Parties")}</w:p>` +
  partiesTable +
  `<w:p>${run("Schedule")}</w:p>` +
  (schedule ? `${scheduleTable}<w:p>${run("End of schedule")}</w:p>` : "") +
  "<w:p/>";

const resolved = async (
  buffer: ArrayBuffer,
  action: "accept" | "reject",
): Promise<string> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
  if (action === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  expect(reviewer.getChanges()).toEqual([]);
  return await documentXmlOf(await reviewer.toBuffer());
};

const rowsMarked = (xml: string, mark: "ins" | "del"): number =>
  (xml.match(new RegExp(`<w:trPr>(?:<[^>]*>)*?<w:${mark} `, "g")) ?? []).length;

describe("a redline across tables keeps them tables", () => {
  test("added and removed rows are tracked rows in place, and both views resolve exactly", async () => {
    const base = await buildTablePackage(documentBody(baseRows(), false));
    const revised = await buildTablePackage(documentBody(revisedRows(), true));
    const baseXml = await documentXmlOf(base);
    const revisedXml = await documentXmlOf(revised);

    const result = await generateRedlineDocx(base, revised, {
      author: "Comparer",
    });
    expect(result.verification).toEqual({ status: "verified" });
    expect(result.skipped).toEqual([]);

    const redline = await documentXmlOf(result.buffer);
    // The definitions table keeps both its removed and its added rows, the
    // new table arrives whole, and every one of its rows is an insertion.
    expect(tableGrids(redline).map((rows) => rows.length)).toEqual([
      ROW_COUNT + 2,
      2,
      3,
    ]);
    expect(rowsMarked(redline, "del")).toBe(REMOVED.size);
    expect(rowsMarked(redline, "ins")).toBe(2 + 3);
    // No cell's text is let out into the body.
    for (const text of bodyParagraphTexts(redline)) {
      expect(text).not.toMatch(/Term|term|means|Milestone|Due in week/);
    }

    const accepted = await resolved(result.buffer, "accept");
    expect(tableGrids(accepted)).toEqual(tableGrids(revisedXml));
    expect(bodyParagraphTexts(accepted)).toEqual(
      bodyParagraphTexts(revisedXml),
    );
    // An added row keeps the formatting of its cells.
    const addedRow = /<w:tr[ >](?:(?!<\/w:tr>)[\s\S])*Added term 2/.exec(
      accepted,
    )?.[0];
    expect(addedRow).toContain("<w:b/>");
    expect(accepted).toContain('<w:footnoteReference w:id="1"/>');

    const rejected = await resolved(result.buffer, "reject");
    expect(tableGrids(rejected)).toEqual(tableGrids(baseXml));
    expect(bodyParagraphTexts(rejected)).toEqual(bodyParagraphTexts(baseXml));
  });

  test("cell edits stay inside their cells", async () => {
    const base = await buildTablePackage(documentBody(baseRows(), false));
    const revised = await buildTablePackage(documentBody(revisedRows(), false));
    const result = await generateRedlineDocx(base, revised);
    const redline = await documentXmlOf(result.buffer);
    const [definitions] = tableGrids(redline);
    const editedRow = definitions?.find(([term]) => term === "Term 9");
    // The edited limb reads both ways inside its own cell.
    expect(editedRow?.[1]).toContain("(b) the ");
    expect(editedRow?.[1]?.split("\n")).toHaveLength(3);
    const tableXml = /<w:tbl[ >][\s\S]*?<\/w:tbl>/.exec(redline)?.[0] ?? "";
    expect(tableXml).toMatch(/<w:ins [^>]*><w:r><w:t[^>]*> revised<\/w:t>/);
  });
});
