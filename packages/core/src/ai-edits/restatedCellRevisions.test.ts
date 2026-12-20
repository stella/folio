import { describe, expect, test } from "bun:test";

/**
 * A tracked cell whose property change states the cell's insertion, deletion
 * or merge a second time, under another id: accepting or rejecting resolves
 * both, all at once or one listed change at a time, and after a save.
 */
import { ZipArchive } from "@stll/docx-core/zip";

import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { FolioDocxReviewer } from "./headless";

const BY = `w:author="Reviewer" w:date="2026-01-01T00:00:00Z"`;
const UNKNOWN = `<x:note xmlns:x="urn:example:notes" x:val="kept"/>`;

const paragraph = (text: string, markup = "") =>
  `<w:p>${markup}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const plainCell = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr>${paragraph(text)}</w:tc>`;

type TrackedCell = {
  id: number;
  record: (id: number) => string;
  text: string;
  span?: string;
  markup?: string;
};
/** The record, and its copy in the property change's earlier properties. */
const trackedCell = ({ id, record, text, span = "", markup }: TrackedCell) =>
  `<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>${record(id)}` +
  `<w:tcPrChange w:id="${id + 1}" ${BY}><w:tcPr><w:tcW w:w="900" w:type="dxa"/>${span}${record(id + 2)}</w:tcPr></w:tcPrChange>` +
  `</w:tcPr>${paragraph(text, markup)}</w:tc>`;
const inserted = (id: number) => `<w:cellIns w:id="${id}" ${BY}/>`;
const deleted = (id: number) => `<w:cellDel w:id="${id}" ${BY}/>`;
const merged = (state: "rest" | "cont") => (id: number) =>
  `<w:cellMerge w:id="${id}" ${BY} w:vMerge="${state}"/>`;

const row = (cells: string, properties = "") =>
  `<w:tr>${properties}${cells}</w:tr>`;
const table = (rows: string) =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>${rows}</w:tbl>`;

const CASES = [
  {
    name: "inserted cells ending a row",
    table: table(
      row(
        plainCell("A") +
          trackedCell({ id: 10, record: inserted, text: "B" }) +
          trackedCell({ id: 20, record: inserted, text: "C" }),
      ) + row(plainCell("D") + plainCell("E") + plainCell("F")),
    ),
    accept: [
      ["A", "B", "C"],
      ["D", "E", "F"],
    ],
    reject: [["A"], ["D", "E", "F"]],
  },
  {
    name: "deleted cells ending a row",
    table: table(
      row(
        plainCell("A") +
          trackedCell({
            id: 10,
            record: deleted,
            text: "B",
            markup: UNKNOWN,
          }) +
          trackedCell({ id: 20, record: deleted, text: "C" }),
      ) + row(plainCell("D") + plainCell("E") + plainCell("F")),
    ),
    accept: [["A"], ["D", "E", "F"]],
    reject: [
      ["A", "B", "C"],
      ["D", "E", "F"],
    ],
  },
  {
    name: "a cell inserted in an inserted row",
    table: table(
      row(plainCell("A") + plainCell("B") + plainCell("C")) +
        row(
          plainCell("D") +
            plainCell("E") +
            trackedCell({ id: 10, record: inserted, text: "F" }),
          `<w:trPr><w:ins w:id="5" ${BY}/></w:trPr>`,
        ),
    ),
    accept: [
      ["A", "B", "C"],
      ["D", "E", "F"],
    ],
    reject: [["A", "B", "C"]],
  },
  {
    name: "cells merged down a column",
    table: table(
      row(
        trackedCell({ id: 10, record: merged("rest"), text: "A" }) +
          plainCell("B") +
          plainCell("C"),
      ) +
        row(
          trackedCell({ id: 20, record: merged("cont"), text: "D" }) +
            plainCell("E") +
            plainCell("F"),
        ),
    ),
    accept: [
      ["A", "B", "C"],
      ["D", "E", "F"],
    ],
    reject: [
      ["A", "B", "C"],
      ["D", "E", "F"],
    ],
  },
] as const;

const open = async (body: string) =>
  FolioDocxReviewer.fromBuffer(
    (
      await buildRawPackage({
        styles: null,
        body: paragraph("Before.") + body + paragraph("After.") + SECTION(),
      })
    ).slice().buffer,
  );

const savedXml = async (reviewer: FolioDocxReviewer): Promise<string> => {
  const zip = await ZipArchive.read(await reviewer.toBuffer());
  const xml = zip.entry("word/document.xml")?.text();
  if (xml === undefined) throw new Error("The package has a document part.");
  return xml;
};

const cellTexts = (xml: string): string[][] =>
  [...xml.matchAll(/<w:tr[ >].*?<\/w:tr>/gsu)].map(([rowXml]) =>
    [...rowXml.matchAll(/<w:tc[ >].*?<\/w:tc>/gsu)].map(([cellXml]) =>
      [...cellXml.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/gu)]
        .map(([, text]) => text ?? "")
        .join(""),
    ),
  );
const verticalMerges = (xml: string) =>
  [...xml.matchAll(/<w:vMerge(?: w:val="(\w+)")?\/>/gu)].map(
    ([, state]) => state ?? "continue",
  );

const decideAll = (
  reviewer: FolioDocxReviewer,
  decision: "accept" | "reject",
  order: "together" | "first" | "last",
) => {
  if (order === "together") {
    if (decision === "accept") reviewer.acceptAll();
    else reviewer.rejectAll();
    return;
  }
  for (;;) {
    const changes = reviewer.getChanges();
    const change = order === "first" ? changes.at(0) : changes.at(-1);
    if (change === undefined) return;
    expect(
      decision === "accept"
        ? reviewer.acceptChange(change)
        : reviewer.rejectChange(change),
    ).toBe(true);
    expect(reviewer.getChanges().length).toBeLessThan(changes.length);
  }
};

describe.each(CASES)("$name", ({ table: body, ...expected }) => {
  test.each(
    (["accept", "reject"] as const).flatMap((decision) =>
      (["together", "first", "last"] as const).flatMap((order) =>
        (["opened", "reopened"] as const).map(
          (source) => [decision, order, source] as const,
        ),
      ),
    ),
  )("%s, decided %s, %s", async (decision, order, source) => {
    const opened = await open(body);
    const reviewer =
      source === "opened"
        ? opened
        : await FolioDocxReviewer.fromBuffer(await opened.toBuffer());
    const before = await savedXml(reviewer);
    decideAll(reviewer, decision, order);
    const xml = await savedXml(reviewer);
    expect(cellTexts(xml)).toEqual(
      expected[decision].map((cells) => [...cells]),
    );
    expect(xml).not.toMatch(/<w:(?:cell(?:Ins|Del|Merge)|tcPrChange)\b/u);
    if (body.includes("cellMerge") && order === "together")
      expect(verticalMerges(xml)).toEqual(
        decision === "accept" ? ["restart", "continue"] : [],
      );
    if (decision === "reject" && before.includes("urn:example:notes"))
      expect(xml).toContain("urn:example:notes");
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    expect(reopened.getChanges()).toEqual([]);
  });

  test("an accepted record is not decided again with its property change", async () => {
    const reviewer = await open(body);
    for (const change of reviewer
      .getChanges()
      .filter(({ type }) => /^(?:cell(?:Ins|Del|Merg)|row)/u.test(type)))
      expect(reviewer.acceptChange(change)).toBe(true);
    const merges = verticalMerges(await savedXml(reviewer));
    reviewer.rejectAll();
    expect(reviewer.getChanges()).toEqual([]);
    const xml = await savedXml(reviewer);
    expect(cellTexts(xml)).toEqual(expected.accept.map((cells) => [...cells]));
    expect(verticalMerges(xml)).toEqual(merges);
  });
});
