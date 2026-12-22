import { expect, spyOn, test } from "bun:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import type { Paragraph, Table } from "../types/document";
import { matchBlocks } from "./sourceBlockMatching";
import { planDocumentBlocks } from "./storyBlockReplay";

const paragraph = (text: string, paraId?: string): Paragraph => ({
  type: "paragraph",
  ...(paraId !== undefined ? { paraId } : {}),
  content: [{ type: "run", content: [{ type: "text", text }] }],
});
const table = (text: string): Table => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [{ type: "tableCell", content: [paragraph(text)] }],
    },
  ],
});

type PairInput = {
  before: (Paragraph | Table)[];
  after: (Paragraph | Table)[];
};
const pairs = ({ before, after }: PairInput) => {
  const xml = before
    .map((b, i) =>
      b.type === "paragraph"
        ? "<w:p/>"
        : `<w:tbl w:rsidR="${String(i).padStart(8, "0")}"/>`,
    )
    .join("");
  return planDocumentBlocks({
    sourceXml: `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${xml}</w:body></w:document>`,
    baseline: { content: before },
    current: { content: after },
    written: { content: after },
    requiresGeneration: () => false,
  })?.matches.map(({ originalIndex, unchanged }) => [originalIndex, unchanged]);
};

test("a later identical object cannot outrank an earlier unused equal block", () => {
  const second = table("X");
  expect(pairs({ before: [table("X"), second], after: [second] })).toEqual([
    [0, true],
  ]);
  const p = paragraph("later", "ABCD1234");
  expect(
    pairs({ before: [paragraph("earlier", "abcd1234"), p], after: [p] }),
  ).toEqual([[0, false]]);
});
test("an id-less paragraph matches only the id-less source and an edited id consumes its slot", () => {
  expect(
    pairs({
      before: [paragraph("X", "1234ABCD"), paragraph("X")],
      after: [
        paragraph("X"),
        paragraph("Y", "1234ABCD"),
        paragraph("X", "1234ABCD"),
      ],
    }),
  ).toEqual([
    [1, true],
    [0, false],
    [undefined, false],
  ]);
});
test("nonmatching candidates survive a later hit in the same coarse bucket", () => {
  const blocks = Array.from("ABCDEFGH", (letter) => table(letter));
  expect(
    pairs({
      before: blocks,
      after: [table("H"), table("B"), table("A"), table("C")],
    }),
  ).toEqual([
    [7, true],
    [1, true],
    [0, true],
    [2, true],
  ]);
});
test("a hash collision keeps both candidates available for exact comparison", () => {
  // With factor 3, Ad and Ba have the same polynomial hash.
  const random = spyOn(Math, "random").mockReturnValue(0);
  try {
    expect(
      pairs({
        before: ["Ad", "Ba", "C", "D", "E"].map(table),
        after: [table("Ba"), table("Ad")],
      }),
    ).toEqual([
      [1, true],
      [0, true],
    ]);
  } finally {
    random.mockRestore();
  }
});
test("queued equal blocks win before new candidates beyond the cursor", () => {
  expect(
    pairs({
      before: [table("B"), table("X"), table("B")],
      after: [table("X"), table("B"), table("B")],
    }),
  ).toEqual([
    [1, true],
    [0, true],
    [2, true],
  ]);
});
test("ordinal fallback follows equality and consumes the source immediately", () => {
  expect(
    pairs({
      before: [table("A"), table("B"), table("C")],
      after: [table("C"), table("Z"), table("B")],
    }),
  ).toEqual([
    [2, true],
    [1, false],
    [undefined, false],
  ]);
});
test("a missed table lookup never serializes a descendant for comparison", () => {
  const marker = "middle cell sentinel";
  const before = [table(marker), table("other")];
  const after = [table("edited"), table(marker)];
  const stringify = spyOn(JSON, "stringify");
  try {
    const result = pairs({ before, after });
    const compared = stringify.mock.calls.some(([value]) => value === marker);
    expect(result).toEqual([
      [0, false],
      [1, false],
    ]);
    expect(compared).toBe(false);
  } finally {
    stringify.mockRestore();
  }
});

for (const kind of ["text", "fractions"]) {
  test(`reversing a crowded bucket of ${kind} takes linear candidate reads`, () => {
    const size = 4096;
    let reads = 0;
    const source = Array.from({ length: size }, (_, i) => {
      const pairedText = i
        .toString(2)
        .padStart(12, "0")
        .replaceAll("0", "Aa")
        .replaceAll("1", "BB");
      const p = paragraph(kind === "text" ? pairedText : "same");
      const { content } = p;
      return {
        ...p,
        formatting: { indentLeft: kind === "text" ? 0 : 10 + i / size },
        get content() {
          // Count visits to source candidates, including the initial bucket scan.
          reads++;
          if (reads > size * 20) throw new Error("Too many candidate reads");
          return content;
        },
      };
    });
    const matches = matchBlocks(source, structuredClone(source).reverse());
    expect(
      matches.every((m, i) => m.originalIndex === size - 1 - i && m.unchanged),
    ).toBe(true);
    expect(reads).toBeLessThanOrEqual(size * 20);
  });
}

test("style numbering is derived, direct numbering is authored, including in crowded buckets", () => {
  const ref = paragraphNumberingReference({ numId: 7, ilvl: 1 });
  const before = Array.from("ABCDE", (text) => ({
    ...paragraph(text),
    formatting: { styleId: "List", numPrFromStyle: ref },
  }));
  expect(
    pairs({
      before,
      after: [
        { ...paragraph("E"), formatting: { styleId: "List" } },
        { ...paragraph("A"), formatting: { styleId: "List", numPr: ref } },
      ],
    }),
  ).toEqual([
    [4, true],
    [undefined, false],
  ]);
});
