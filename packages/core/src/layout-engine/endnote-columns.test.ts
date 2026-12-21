import { expect, test } from "bun:test";

import { layoutDocument } from "./index";
import type { LayoutOptions, Measure, ParagraphBlock } from "./types";

function endnoteColumns({
  count = 2,
  body = 5,
  notes = 4,
  pageHeight = 600,
  balancing = "balanced",
  pageBreak = false,
}: {
  count?: number;
  body?: number;
  notes?: number;
  pageHeight?: number;
  balancing?: LayoutOptions["columnBalancing"];
  pageBreak?: boolean;
} = {}) {
  const blocks: ParagraphBlock[] = [];
  const measures: Measure[] = [];
  const noteStoryByBlockId = new Map<
    string,
    { kind: "endnote"; noteId: number }
  >();
  for (let i = 0; i < body + notes + 1; i++) {
    const id = String(i);
    if (i > body)
      noteStoryByBlockId.set(id, { kind: "endnote", noteId: i - body });
    blocks.push({
      id,
      kind: "paragraph",
      runs: [{ kind: "text", text: id }],
      attrs:
        i === body
          ? { keepNext: true }
          : { pageBreakBefore: pageBreak && i === 1 },
    });
    measures.push({
      kind: "paragraph",
      totalHeight: 20,
      lines: [
        {
          fromRun: 0,
          toRun: 0,
          fromChar: 0,
          toChar: id.length,
          width: 20,
          lineHeight: 20,
          ascent: 12,
          descent: 4,
        },
      ],
    });
  }
  const options: LayoutOptions = {
    pageSize: { w: 620, h: pageHeight },
    margins: { top: 20, right: 20, bottom: 20, left: 20 },
    columns: { count, gap: 20 },
    columnBalancing: balancing,
    noteAreas: {
      separatorBlockIds: new Map([[String(body), "separator"]]),
      noteStoryByBlockId,
    },
  };
  return layoutDocument(blocks, measures, options);
}

test("balanced endnotes begin after a shared separator across columns", () => {
  for (const count of [2, 3]) {
    const body = count * 3 - 1;
    const notes = count * 2;
    const { pages } = endnoteColumns({ count, body, notes });
    expect(pages).toHaveLength(1);
    const page = pages.at(0);
    expect(page?.fragments.map(({ x, y }) => [x, y])).toEqual([
      ...Array.from({ length: body }, (_, i) => [
        20 + (Math.floor(i / 3) * 600) / count,
        20 + (i % 3) * 20,
      ]),
      [20, 80],
      ...Array.from({ length: notes }, (_, i) => [
        20 + (Math.floor(i / 2) * 600) / count,
        100 + (i % 2) * 20,
      ]),
    ]);
    expect(page?.noteSeparators).toHaveLength(1);
    expect(page?.endnoteIds).toEqual(
      Array.from({ length: notes }, (_, i) => i + 1),
    );
  }
});

test("natural flow, one column, and authored page breaks remain in control", () => {
  for (const options of [{ count: 1 }, { balancing: "natural" }] as const) {
    const { pages } = endnoteColumns(options);
    expect(pages).toHaveLength(1);
    expect(pages.at(0)?.fragments.map(({ x, y }) => [x, y])).toEqual(
      Array.from({ length: 10 }, (_, i) => [20, 20 + i * 20]),
    );
  }
  expect(
    endnoteColumns({ pageBreak: true })
      .pages.at(0)
      ?.fragments.map((f) => f.blockId),
  ).toEqual(["0"]);
});

test("a spilling area retains normal pagination and keeps its separator with the first note", () => {
  const { pages } = endnoteColumns({ pageHeight: 120, body: 7, notes: 6 });
  expect(pages).toHaveLength(2);
  expect(pages.at(0)?.fragments.map((f) => f.blockId)).toEqual([
    "0",
    "1",
    "2",
    "3",
    "4",
    "5",
    "6",
  ]);
  expect(pages.at(1)?.fragments.map((f) => f.blockId)).toEqual([
    "7",
    "8",
    "9",
    "10",
    "11",
    "12",
    "13",
  ]);
});
