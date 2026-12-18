import { describe, expect, test } from "bun:test";

import type {
  FieldRun,
  FlowBlock,
  MeasuredFieldText,
  Page,
  PageMargins,
  ParagraphBlock,
  ParagraphFragment,
  TableBlock,
  TableFragment,
} from "../layout-engine/types";
import { DEFAULT_FIELD_CLOCK, type FieldClock } from "./fieldClock";
import {
  buildStoryFieldValues,
  PAINTED_STORY,
  resolveFieldValues,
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
  toLine: 1,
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

const storyFields = (
  story: (typeof PAINTED_STORY)[keyof typeof PAINTED_STORY],
  blocks: readonly FlowBlock[],
  pageCount: number,
  inputs?: Partial<StoryFieldInputs>,
) =>
  buildStoryFieldValues({
    blocks,
    story,
    pageCount,
    clock: NEW_YEAR_2026,
    ...(inputs === undefined ? {} : { inputs }),
  });
const furnitureFields = (
  blocks: readonly FlowBlock[],
  pageCount: number,
  inputs?: Partial<StoryFieldInputs>,
) => storyFields(PAINTED_STORY.furniture, blocks, pageCount, inputs);

describe("resolveFieldValues", () => {
  test("evaluates each field for the page its block lands on", () => {
    const blocks: FlowBlock[] = [
      para("a", [field(10, "PAGE")]),
      para("b", [field(20, "PAGE"), field(30, "NUMPAGES")]),
    ];
    const pages = [page(1, ["a"]), page(3, ["b"])];

    const { values } = resolveFieldValues(blocks, pages, shared());

    expect(values.get(10)).toEqual(perPage("1")); // block a on page 1
    expect(values.get(20)).toEqual(perPage("3")); // block b on page 3
    expect(values.get(30)).toEqual(perPage("4")); // NUMPAGES = totalPages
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

    const { values } = resolveFieldValues(
      blocks,
      [page(1, ["a"]), page(3, ["b"])],
      shared(),
    );

    expect(values.get(10)).toEqual(perPage("5"));
    expect(values.get(20)).toEqual(perPage("7"));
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

    expect(
      resolveFieldValues(blocks, [logicalPage], shared()).values.get(10),
    ).toEqual(perPage("13"));
  });

  test("resolves PAGEREF and SEQ from the shared inputs", () => {
    const blocks: FlowBlock[] = [
      para("a", [field(10, "PAGEREF _Ref1 \\h"), field(20, "SEQ Figure")]),
    ];
    const pages = [page(1, ["a"])];

    const { values } = resolveFieldValues(
      blocks,
      pages,
      shared({
        bookmarkPages: new Map([["_Ref1", 7]]),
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

    const { values } = resolveFieldValues(
      blocks,
      pages,
      shared({ bookmarkPages: new Map([["_Ref1", 9]]) }),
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

    const { values } = resolveFieldValues(
      [table],
      pages,
      shared({ sectionPageCounts: new Map([[1, 7]]) }),
    );

    expect(values.get(10)).toEqual(perPage("9"));
    expect(values.get(20)).toEqual(perPage("10"));
    expect(values.get(30)).toEqual(perPage("7"));
  });

  test("a field with no fragment for its block falls back to page 1", () => {
    const blocks: FlowBlock[] = [para("orphan", [field(10, "PAGE")])];
    const { values } = resolveFieldValues(blocks, [], shared());
    expect(values.get(10)).toEqual(perPage("1"));
  });

  test("changed flags whether a field measures unlike its cached result", () => {
    // fallback "?" (from the helper) != resolved page -> changed.
    const onPage2 = resolveFieldValues(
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
    const stable = resolveFieldValues(
      [para("a", [matching])],
      [page(2, ["a"])],
      shared({ bookmarkPages: new Map([["_Ref1", 2]]) }),
    );
    expect(stable.changed).toBe(false);

    // A page number paints per page, which its cached result cannot carry,
    // even when the text matches.
    const pageNumber = resolveFieldValues(
      [para("a", [{ ...matching, instruction: "PAGE" }])],
      [page(2, ["a"])],
      shared(),
    );
    expect(pageNumber.changed).toBe(true);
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
      bookmarkPages: new Map([["_x", 12]]),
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

  test("runs STYLEREF under the page's heading in furniture, not in a note", () => {
    const blocks: FlowBlock[] = [
      para("p", [
        { ...field(10, 'STYLEREF "Heading 1"'), fallback: "cached" },
        field(20, "PAGE"),
      ]),
    ];

    const furniture = storyFields(PAINTED_STORY.furniture, blocks, 3);
    const note = storyFields(PAINTED_STORY.note, blocks, 3);

    expect(furniture.get(10)).toEqual(perPage("cached"));
    expect(note.get(10)).toEqual(fixed("cached"));
    expect(note.get(20)).toEqual(perPage("3"));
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
