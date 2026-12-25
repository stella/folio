import { describe, expect, test } from "bun:test";

import {
  fieldCell,
  type FieldTable,
  fieldTable,
  fieldTextBox,
} from "../layout-engine/__tests__/tableFieldRows";
import { NO_NESTED_OPENINGS } from "../layout-engine/measure/tableFragmentRows";
import type {
  FieldRun,
  FlowBlock,
  Measure,
  MeasuredFieldText,
  Page,
  PageMargins,
  ParagraphBlock,
  ParagraphFragment,
  TableBlock,
  TableFragment,
} from "../layout-engine/types";
import { DEFAULT_FIELD_CLOCK, type FieldClock } from "./fieldClock";
import { createFlowPlaces } from "./flowPlaces";
import {
  buildNotePlaces,
  buildStoryFieldValues,
  resolveFieldValues,
  resolveNoteFieldValues,
} from "./resolveFieldValues";
import type { SharedFieldInputs, StoryFieldInputs } from "./resolveFieldValues";

const NEW_YEAR_2026: FieldClock = {
  ...DEFAULT_FIELD_CLOCK,
  instant: new Date("2026-01-01T00:00:00Z"),
};

const MARGINS: PageMargins = { top: 96, right: 96, bottom: 96, left: 96 };

const field = (pmStart: number, instruction: string): FieldRun => ({
  kind: "field",
  fieldType: "OTHER",
  instruction,
  pmStart,
  fallback: "?",
});

const para = (id: string, fields: FieldRun[]): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: fields,
});

const fragment = (blockId: string): ParagraphFragment => ({
  kind: "paragraph",
  blockId,
  x: 0,
  y: 0,
  width: 600,
  height: 20,
  fromLine: 0,
  toLine: 100,
});

const tableFragment = (
  blockId: string,
  fromRow: number,
  toRow: number,
): TableFragment => ({
  kind: "table",
  blockId,
  x: 0,
  y: 0,
  width: 600,
  height: 20,
  fromRow,
  toRow,
});

const page = (number: number, blockIds: string[]): Page => ({
  number,
  logicalNumber: number,
  fragments: blockIds.map(fragment),
  margins: MARGINS,
  size: { w: 816, h: 1056 },
});

const shared = (over: Partial<SharedFieldInputs> = {}): SharedFieldInputs => ({
  totalPages: 4,
  bookmarkPages: new Map(),
  bookmarkText: new Map(),
  seqValues: new Map(),
  sectionPageCounts: new Map(),
  clock: NEW_YEAR_2026,
  ...over,
});

const perPage = (measureText: string): MeasuredFieldText => ({
  type: "perPage",
  measureText,
});
const fixed = (text: string): MeasuredFieldText => ({ type: "fixed", text });

const furnitureFields = (
  blocks: readonly FlowBlock[],
  pageCount: number,
  inputs?: Partial<StoryFieldInputs>,
) =>
  buildStoryFieldValues({
    blocks,
    pageCount,
    clock: NEW_YEAR_2026,
    ...(inputs === undefined ? {} : { inputs }),
  });

/** One line per run, so line `n` holds run `n`. */
const measureOf = (block: FlowBlock): Measure => {
  switch (block.kind) {
    case "paragraph":
      return {
        kind: "paragraph",
        totalHeight: 20 * block.runs.length,
        lines: block.runs.map((_run, index) => ({
          fromRun: index,
          fromChar: 0,
          toRun: index,
          toChar: 1,
          width: 10,
          ascent: 16,
          descent: 4,
          lineHeight: 20,
        })),
      };
    case "table":
      return {
        kind: "table",
        rows: [],
        columnWidths: [],
        totalWidth: 0,
        totalHeight: 0,
      };
    default:
      return expect.unreachable(`no fixture measure for a ${block.kind}`);
  }
};

const resolve = (
  blocks: readonly FlowBlock[],
  pages: readonly Page[],
  inputs: SharedFieldInputs,
) =>
  resolveFieldValues({
    places: createFlowPlaces({
      blocks,
      measures: blocks.map(measureOf),
      pages,
    }),
    shared: inputs,
  });

describe("resolveFieldValues", () => {
  test("evaluates each field for the page its block lands on", () => {
    const blocks: FlowBlock[] = [
      para("a", [field(10, "PAGE")]),
      para("b", [field(20, "PAGE"), field(30, "NUMPAGES")]),
    ];
    const pages = [page(1, ["a"]), page(3, ["b"])];

    const { values } = resolve(blocks, pages, shared());

    expect(values.get(10)).toEqual(fixed("1")); // block a on page 1
    expect(values.get(20)).toEqual(fixed("3")); // block b on page 3
    expect(values.get(30)).toEqual(fixed("4")); // NUMPAGES = totalPages
  });

  test("evaluates an = formula over nested page fields per page", () => {
    const formula: FieldRun = {
      ...field(10, " = PAGE + NUMPAGES "),
      formula: [
        { kind: "text", text: " = " },
        { kind: "field", instruction: " PAGE " },
        { kind: "text", text: " + " },
        { kind: "field", instruction: " NUMPAGES " },
      ],
    };
    const blocks = [
      para("a", [formula]),
      para("b", [{ ...formula, pmStart: 20 }]),
    ];

    const { values } = resolve(
      blocks,
      [page(1, ["a"]), page(3, ["b"])],
      shared(),
    );

    expect(values.get(10)).toEqual(fixed("5"));
    expect(values.get(20)).toEqual(fixed("7"));
    expect(furnitureFields(blocks, 6).get(10)).toEqual({
      type: "perPage",
      measureText: "10",
    });
    // Reserved at the widest page: `NUMPAGES - PAGE` is widest on page 1.
    const remaining: FieldRun = {
      ...field(30, " = NUMPAGES - PAGE "),
      formula: [
        { kind: "text", text: " = " },
        { kind: "field", instruction: " NUMPAGES " },
        { kind: "text", text: " - " },
        { kind: "field", instruction: " PAGE " },
      ],
    };
    expect(furnitureFields([para("f", [remaining])], 100).get(30)).toEqual({
      type: "perPage",
      measureText: "99",
    });
  });

  test("evaluates PAGE from the authored logical number", () => {
    const blocks = [para("a", [field(10, "PAGE")])];
    const logicalPage = { ...page(1, ["a"]), logicalNumber: 13 };

    expect(resolve(blocks, [logicalPage], shared()).values.get(10)).toEqual(
      fixed("13"),
    );
  });

  test("resolves PAGEREF and SEQ from the shared inputs", () => {
    const blocks: FlowBlock[] = [
      para("a", [field(10, "PAGEREF _Ref1 \\h"), field(20, "SEQ Figure")]),
    ];
    const pages = [page(1, ["a"])];

    const { values } = resolve(
      blocks,
      pages,
      shared({
        bookmarkPages: new Map([["_ref1", { number: 7 }]]),
        seqValues: new Map([[20, 3]]),
      }),
    );

    expect(values.get(10)).toEqual(fixed("7"));
    expect(values.get(20)).toEqual(fixed("3"));
  });

  test("preserves locked field fallback values", () => {
    const lockedPage: FieldRun = {
      ...field(10, "PAGE"),
      fallback: "cached page",
      fldLock: true,
    };
    const lockedReference: FieldRun = {
      ...field(20, "PAGEREF _Ref1 \\h"),
      fallback: "cached ref",
      fldLock: true,
    };
    const blocks: FlowBlock[] = [para("a", [lockedPage, lockedReference])];
    const pages = [page(3, ["a"])];

    const { values } = resolve(
      blocks,
      pages,
      shared({ bookmarkPages: new Map([["_ref1", { number: 9 }]]) }),
    );

    expect(values.get(10)).toEqual(fixed("cached page"));
    expect(values.get(20)).toEqual(fixed("cached ref"));
  });

  test("evaluates fields inside split tables for their row page", () => {
    const table: TableBlock = {
      kind: "table",
      id: "table",
      rows: [
        {
          id: "r0",
          cells: [{ id: "c0", blocks: [para("row0", [field(10, "PAGE")])] }],
        },
        {
          id: "r1",
          cells: [
            {
              id: "c1",
              blocks: [
                para("row1", [field(20, "PAGE"), field(30, "SECTIONPAGES")]),
              ],
            },
          ],
        },
      ],
    };
    const pages: Page[] = [
      {
        number: 9,
        logicalNumber: 9,
        fragments: [tableFragment("table", 0, 1)],
        margins: MARGINS,
        size: { w: 816, h: 1056 },
        sectionIndex: 0,
      },
      {
        number: 10,
        logicalNumber: 10,
        fragments: [tableFragment("table", 1, 2)],
        margins: MARGINS,
        size: { w: 816, h: 1056 },
        sectionIndex: 1,
      },
    ];

    const { values } = resolve(
      [table],
      pages,
      shared({ sectionPageCounts: new Map([[1, 7]]) }),
    );

    expect(values.get(10)).toEqual(fixed("9"));
    expect(values.get(20)).toEqual(fixed("10"));
    expect(values.get(30)).toEqual(fixed("7"));
  });

  test("a field with no fragment for its block falls back to page 1", () => {
    const blocks: FlowBlock[] = [para("orphan", [field(10, "PAGE")])];
    const { values } = resolve(blocks, [], shared());
    expect(values.get(10)).toEqual(fixed("1"));
  });

  test("changed flags whether a field measures unlike its cached result", () => {
    // fallback "?" (from the helper) != resolved page -> changed.
    const onPage2 = resolve(
      [para("a", [field(10, "PAGE")])],
      [page(2, ["a"])],
      shared(),
    );
    expect(onPage2.changed).toBe(true);

    // A field painted once whose fallback already equals its value: unchanged.
    const matching: FieldRun = {
      kind: "field",
      fieldType: "OTHER",
      instruction: "PAGEREF _Ref1 \\h",
      pmStart: 10,
      fallback: "2",
    };
    const stable = resolve(
      [para("a", [matching])],
      [page(2, ["a"])],
      shared({ bookmarkPages: new Map([["_ref1", { number: 2 }]]) }),
    );
    expect(stable.changed).toBe(false);

    // A page number painted once, already at its page's value: unchanged.
    const pageNumber = resolve(
      [para("a", [{ ...matching, instruction: "PAGE" }])],
      [page(2, ["a"])],
      shared(),
    );
    expect(pageNumber.changed).toBe(false);
  });

  test("evaluates a field for the page of the line that holds it", () => {
    const blocks = [para("split", [field(10, "PAGE"), field(20, "PAGE")])];
    const pages: Page[] = [
      { ...page(9, []), fragments: [{ ...fragment("split"), toLine: 1 }] },
      {
        ...page(10, []),
        fragments: [{ ...fragment("split"), fromLine: 1, toLine: 2 }],
      },
    ];

    const { values } = resolve(blocks, pages, shared());

    expect(values.get(10)).toEqual(fixed("9"));
    expect(values.get(20)).toEqual(fixed("10"));
  });

  test("needs the measures the pages were laid out from", () => {
    expect(() =>
      createFlowPlaces({
        blocks: [para("a", [field(10, "PAGE")])],
        measures: [],
        pages: [],
      }),
    ).toThrow("one measure per block");
  });
});

describe("buildStoryFieldValues", () => {
  test("reserves page-number fields at the widest page width", () => {
    const blocks: FlowBlock[] = [
      para("p", [
        field(10, "PAGE"),
        field(20, "NUMPAGES"),
        field(30, "SECTIONPAGES"),
      ]),
    ];

    const values = furnitureFields(blocks, 42);

    // All three reserve the largest page count's width.
    expect(values.get(10)).toEqual({ type: "perPage", measureText: "42" });
    expect(values.get(20)).toEqual({ type: "perPage", measureText: "42" });
    expect(values.get(30)).toEqual({ type: "perPage", measureText: "42" });
  });

  test("measures resolvable header/footer fields with shared inputs", () => {
    const blocks: FlowBlock[] = [
      para("p", [
        field(10, "PAGE \\* ROMAN"),
        field(20, "PAGEREF _x \\h"),
        field(30, "REF _caption"),
        field(40, "SEQ Figure"),
      ]),
    ];

    const values = furnitureFields(blocks, 4, {
      bookmarkPages: new Map([["_x", { number: 12 }]]),
      bookmarkText: new Map([["_caption", "Figure 2: Caption"]]),
      seqValues: new Map([[40, 3]]),
    });

    expect(values.get(10)).toEqual({ type: "perPage", measureText: "IV" });
    expect(values.get(20)).toEqual({ type: "fixed", text: "12" });
    expect(values.get(30)).toEqual({
      type: "fixed",
      text: "Figure 2: Caption",
    });
    expect(values.get(40)).toEqual({ type: "fixed", text: "3" });
  });

  test("evaluates a clock or locked field once, to be painted as measured", () => {
    const blocks: FlowBlock[] = [
      para("p", [
        field(10, 'DATE \\@ "yyyy-MM-dd"'),
        { ...field(20, "PAGE"), fldLock: true, fallback: "7" },
      ]),
    ];

    const values = furnitureFields(blocks, 9);

    expect(values.get(10)).toEqual({ type: "fixed", text: "2026-01-01" });
    expect(values.get(20)).toEqual({ type: "fixed", text: "7" });
  });

  test("runs STYLEREF under the page's heading", () => {
    const values = furnitureFields(
      [
        para("p", [
          { ...field(10, 'STYLEREF "Heading 1"'), fallback: "cached" },
        ]),
      ],
      3,
    );

    expect(values.get(10)).toEqual(perPage("cached"));
  });
  test("reserves formatted PAGE fields at a wider display value", () => {
    const blocks: FlowBlock[] = [
      para("p", [field(10, "PAGE \\* ROMAN"), field(20, "PAGE")]),
    ];

    const values = furnitureFields(blocks, 9);

    expect(values.get(10)).toEqual({ type: "perPage", measureText: "VIII" });
    expect(values.get(20)).toEqual({ type: "perPage", measureText: "9" });
  });

  test("measures SECTIONPAGES against section page counts", () => {
    const blocks: FlowBlock[] = [
      para("p", [
        field(10, "SECTIONPAGES"),
        field(20, "SECTIONPAGES \\* ROMAN"),
      ]),
    ];

    const values = furnitureFields(blocks, 9, {
      sectionPageCounts: new Map([
        [0, 1],
        [1, 8],
      ]),
    });

    expect(values.get(10)).toEqual({ type: "perPage", measureText: "8" });
    expect(values.get(20)).toEqual({ type: "perPage", measureText: "VIII" });
  });
});

describe("resolveNoteFieldValues", () => {
  const note = { kind: "footnote", noteId: 1 } as const;
  const blocks: FlowBlock[] = [
    para("n", [
      field(10, "PAGE"),
      field(20, "SECTIONPAGES"),
      field(30, "PAGEREF _Ref1 \\h"),
      { ...field(40, 'STYLEREF "Heading 1"'), fallback: "cached" },
    ]),
  ];

  test("evaluates a note's fields for the page it lands on, once", () => {
    const places = buildNotePlaces(
      [
        page(1, []),
        { ...page(2, []), sectionIndex: 1, footnoteIds: [1] },
        { ...page(3, []), sectionIndex: 1, footnoteIds: [1] },
      ],
      () => undefined,
    );

    const values = resolveNoteFieldValues(blocks, note, {
      places,
      shared: shared({
        bookmarkPages: new Map([["_ref1", { number: 7 }]]),
        sectionPageCounts: new Map([
          [0, 1],
          [1, 2],
        ]),
      }),
    });

    expect(values.get(10)).toEqual(fixed("2"));
    expect(values.get(20)).toEqual(fixed("2"));
    expect(values.get(30)).toEqual(fixed("7"));
    // As in the body, a note keeps a STYLEREF's cached result.
    expect(values.get(40)).toEqual(fixed("cached"));
  });

  test("places an endnote by the page its blocks land on", () => {
    const endnote = { kind: "endnote", noteId: 4 } as const;
    const places = buildNotePlaces(
      [page(1, ["body"]), page(2, ["body", "endnote-4"])],
      (blockId) => (blockId === "endnote-4" ? endnote : undefined),
    );

    expect(
      resolveNoteFieldValues(blocks, endnote, { places, shared: shared() }).get(
        10,
      ),
    ).toEqual(fixed("2"));
  });
});

describe("a field in a table row split over pages", () => {
  type Showing = Partial<
    Pick<
      TableFragment,
      "topClip" | "bottomClip" | "cellBands" | "headerRowCount" | "opening"
    >
  > & { readonly fromRow: number; readonly toRow: number };

  const showingPage = (number: number, showing: Showing): Page => ({
    number,
    logicalNumber: number,
    fragments: [
      { ...tableFragment("t", showing.fromRow, showing.toRow), ...showing },
    ],
    margins: MARGINS,
    size: { w: 816, h: 1056 },
  });

  const resolveShown = (
    { block, measure }: FieldTable,
    showings: readonly Showing[],
  ) =>
    resolveFieldValues({
      places: createFlowPlaces({
        blocks: [block],
        measures: [measure],
        pages: showings.map((showing, index) =>
          showingPage(index + 1, showing),
        ),
      }),
      shared: shared(),
    });

  /** Each field's text; placement finds a page for every one. */
  const pagesOf = (
    table: FieldTable,
    showings: readonly Showing[],
  ): Map<number, string> => {
    const { values, unplaced } = resolveShown(table, showings);
    expect(unplaced).toEqual([]);
    return new Map(
      [...values].map(([pmStart, value]) => [
        pmStart,
        value.type === "fixed" ? value.text : value.measureText,
      ]),
    );
  };

  test("a line ending exactly at the cut stays on the page above it", () => {
    const table = fieldTable("t", [
      { cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4] })] },
    ]);
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 1, bottomClip: 40 },
      { fromRow: 0, toRow: 1, topClip: 40 },
    ]);
    expect([...pages]).toEqual([
      [1, "1"],
      [2, "1"],
      [3, "2"],
      [4, "2"],
    ]);
  });

  test("a cut that runs per cell places each cell's field by its own band", () => {
    const table = fieldTable("t", [
      {
        cells: [
          fieldCell({ id: "a", pmStarts: [1, 2] }),
          fieldCell({ id: "b", pmStarts: [3, 4] }),
        ],
      },
    ]);
    // Both second lines end 40px into the row; the first page shows cell a
    // through 40px and cell b only through 20px.
    const pages = pagesOf(table, [
      {
        fromRow: 0,
        toRow: 1,
        bottomClip: 40,
        cellBands: [
          [
            { top: 0, bottom: 40 },
            { top: 0, bottom: 20 },
          ],
        ],
      },
      {
        fromRow: 0,
        toRow: 1,
        topClip: 20,
        cellBands: [
          [
            { top: 40, bottom: 80 },
            { top: 20, bottom: 80 },
          ],
        ],
      },
    ]);
    expect(pages.get(2)).toBe("1");
    expect(pages.get(3)).toBe("1");
    expect(pages.get(4)).toBe("2");
  });

  test("each part tests a line in its own opening's geometry", () => {
    const table = fieldTable("t", [
      { cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4, 5] })] },
    ]);
    // Later slices open the cell 10px lower: its unshown lines move down by
    // that, so the fourth line lies 70 to 90px into the row from page 2 on.
    const opening = {
      cells: [],
      cellsAbove: [],
      gaps: [
        {
          rowIndex: 0,
          cellIndex: 0,
          anchor: { kind: "line" as const, block: 0, line: 2 },
          by: 10,
        },
      ],
      rows: [],
      nested: NO_NESTED_OPENINGS,
    };
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 1, bottomClip: 40 },
      { fromRow: 0, toRow: 1, topClip: 40, bottomClip: 70, opening },
      { fromRow: 0, toRow: 1, topClip: 70, opening },
    ]);
    expect(pages.get(3)).toBe("2");
    expect(pages.get(4)).toBe("3");
  });

  test("a field in a nested table takes the page showing its line of the outer row", () => {
    const nested = fieldTable("inner", [
      { cells: [fieldCell({ id: "inner-a", pmStarts: [10, 11, 12] })] },
    ]);
    const table = fieldTable("t", [
      { cells: [fieldCell({ id: "a", pmStarts: [1, 2], after: nested })] },
    ]);
    // The nested lines end 60, 80 and 100px into the outer row.
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 1, bottomClip: 80 },
      { fromRow: 0, toRow: 1, topClip: 80 },
    ]);
    expect(pages.get(11)).toBe("1");
    expect(pages.get(12)).toBe("2");
  });

  test("a page number in a repeated header row paints each copy's page", () => {
    const table = fieldTable("t", [
      {
        cells: [fieldCell({ id: "head", pmStarts: [1, 2] })],
        isHeader: true,
      },
      { cells: [fieldCell({ id: "a", pmStarts: [3] })] },
    ]);
    const locked = table.block.rows[0]?.cells[0]?.blocks[0];
    if (locked?.kind !== "paragraph" || locked.runs[1]?.kind !== "field") {
      throw new Error("Expected the header paragraph's second field");
    }
    locked.runs[1].fldLock = true;
    const pages = Array.from({ length: 10 }, (_page, index) =>
      index === 0
        ? { fromRow: 0, toRow: 2 }
        : { fromRow: 1, toRow: 2, headerRowCount: 1 },
    );
    const { values, unplaced } = resolveShown(table, pages);
    expect(unplaced).toEqual([]);
    expect(values.get(1)).toEqual({ type: "perPage", measureText: "10" });
    // A locked field keeps its cached result on every copy.
    expect(values.get(2)).toEqual(fixed("?"));
  });

  test("a field in a text box takes the page showing the box", () => {
    const table = fieldTable("t", [
      {
        cells: [
          fieldCell({
            id: "a",
            pmStarts: [1, 2],
            after: fieldTextBox("box", [10, 11]),
          }),
        ],
      },
    ]);
    // The box runs from 40 to 80px into the row.
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 1, bottomClip: 40 },
      { fromRow: 0, toRow: 1, topClip: 40 },
    ]);
    expect(pages.get(2)).toBe("1");
    expect(pages.get(10)).toBe("2");
    expect(pages.get(11)).toBe("2");
  });

  test("a fixed-height row paints a line across its bottom on its last slice", () => {
    const table = fieldTable("t", [
      {
        cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4] })],
        exactHeight: 50,
      },
    ]);
    // The row clips at 50px: the third line runs across that edge and paints
    // clipped on the second slice; the fourth starts below it and paints
    // nowhere, so it takes the row's first page.
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 1, bottomClip: 20 },
      { fromRow: 0, toRow: 1, topClip: 20, bottomClip: 50 },
    ]);
    expect([...pages]).toEqual([
      [1, "1"],
      [2, "2"],
      [3, "2"],
      [4, "1"],
    ]);
  });

  test("a fixed-height row clips away a line whose glyphs lie below it, though its line box starts inside", () => {
    // 10px leading puts each line's glyphs 5px below its top: the third line
    // starts at 40px, but its glyphs start at the 45px clip.
    const table = fieldTable("t", [
      {
        cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4], leading: 10 })],
        exactHeight: 45,
      },
    ]);
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 1, bottomClip: 20 },
      { fromRow: 0, toRow: 1, topClip: 20, bottomClip: 45 },
    ]);
    expect([...pages]).toEqual([
      [1, "1"],
      [2, "2"],
      [3, "1"],
      [4, "1"],
    ]);
  });

  test("a line one part leaves below its cut and the next clips away takes the row's first page", () => {
    // 10px leading puts each line's glyphs 5px below its top. Page 2 opens
    // the cell 25px lower from its second line on, so the second line's
    // glyphs start at 50px, below the 45px clip.
    const table = fieldTable("t", [
      {
        cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4], leading: 10 })],
        exactHeight: 45,
      },
    ]);
    const opening = {
      cells: [],
      cellsAbove: [],
      gaps: [
        {
          rowIndex: 0,
          cellIndex: 0,
          anchor: { kind: "line" as const, block: 0, line: 1 },
          by: 25,
        },
      ],
      rows: [],
      nested: NO_NESTED_OPENINGS,
    };
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 1, bottomClip: 20 },
      { fromRow: 0, toRow: 1, topClip: 20, bottomClip: 45, opening },
    ]);
    expect([...pages]).toEqual([
      [1, "1"],
      [2, "1"],
      [3, "1"],
      [4, "1"],
    ]);
  });

  test("a fixed-height row paints glyphs that overhang its bottom on its last slice", () => {
    // -10px leading lifts each line's glyphs 5px above its top: the fourth
    // line starts at the 60px clip, but its glyphs reach 5px above it.
    const table = fieldTable("t", [
      {
        cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4], leading: -10 })],
        exactHeight: 60,
      },
    ]);
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 1, bottomClip: 20 },
      { fromRow: 0, toRow: 1, topClip: 20, bottomClip: 60 },
    ]);
    expect([...pages]).toEqual([
      [1, "1"],
      [2, "1"],
      [3, "2"],
      [4, "2"],
    ]);
  });

  test("lines below every part of a row that is not fixed-height are reported", () => {
    const table = fieldTable("t", [
      { cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4] })] },
    ]);
    // The row is 80px tall, but its parts end at 40px.
    const { values, unplaced } = resolveShown(table, [
      { fromRow: 0, toRow: 1, bottomClip: 20 },
      { fromRow: 0, toRow: 1, topClip: 20, bottomClip: 40 },
    ]);
    expect(unplaced.map(({ pmStart }) => pmStart)).toEqual([3, 4]);
    expect(values.get(2)).toEqual(fixed("2"));
  });

  test("a line no part of its row holds is reported, on the row's first page", () => {
    const table = fieldTable("t", [
      { cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4] })] },
    ]);
    // Nothing shows 40 to 60px into the row.
    const { values, unplaced } = resolveShown(table, [
      { fromRow: 0, toRow: 1, bottomClip: 40 },
      { fromRow: 0, toRow: 1, topClip: 60 },
    ]);
    expect(unplaced.map(({ pmStart }) => pmStart)).toEqual([3]);
    expect(values.get(3)).toEqual(fixed("1"));
    expect(values.get(4)).toEqual(fixed("2"));
  });

  test("a split row under a repeated header row places its fields by line", () => {
    const table = fieldTable("t", [
      { cells: [fieldCell({ id: "head", pmStarts: [1] })], isHeader: true },
      { cells: [fieldCell({ id: "a", pmStarts: [2] })] },
      { cells: [fieldCell({ id: "b", pmStarts: [3, 4, 5] })] },
    ]);
    const pages = pagesOf(table, [
      { fromRow: 0, toRow: 2 },
      { fromRow: 2, toRow: 3, headerRowCount: 1, bottomClip: 40 },
      { fromRow: 2, toRow: 3, headerRowCount: 1, topClip: 40 },
    ]);
    expect([...pages]).toEqual([
      [1, "1"],
      [2, "1"],
      [3, "2"],
      [4, "2"],
      [5, "3"],
    ]);
  });
});
