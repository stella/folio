import { expect, test } from "bun:test";

import { pixelsToEmu } from "../../utils/units";
import { layoutDocument } from "../index";
import { resolveEffectiveParagraphSpacingTree } from "../paragraphSpacing";
import type {
  FlowBlock,
  ParagraphBlock,
  TableBlock,
  TextBoxBlock,
} from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureBlocks } from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";
import { collectTablePlacements } from "./pageAnchoredTable";
import {
  hasSettledRaisedTableWrap,
  settleBodyFloatingWrap,
} from "./raisedTableWrap";

const paragraph = (id: string, lines: readonly string[]): ParagraphBlock => ({
  kind: "paragraph",
  id,
  attrs: { keepLines: true },
  runs: lines.flatMap((text, index) =>
    index === 0
      ? [{ kind: "text", text }]
      : [{ kind: "lineBreak" }, { kind: "text", text }],
  ),
});

const table = (topFromText: number): TableBlock => ({
  kind: "table",
  id: "floating-table",
  columnWidths: [60],
  rows: [{ cells: [{ blocks: [paragraph("cell", ["Cell"])] }] }],
  floating: { horzAnchor: "text", vertAnchor: "text", tblpY: 0, topFromText },
});

test("inside tables and body wrapping follow the physical side of each page", () => {
  withFakeTextMeasure(() => {
    const facingTable = (id: string): TableBlock => ({
      ...table(0),
      id,
      floating: {
        horzAnchor: "margin",
        vertAnchor: "text",
        tblpXSpec: "inside",
      },
    });
    const blocks: FlowBlock[] = [
      facingTable("odd-table"),
      paragraph("odd-body", ["Odd"]),
      { kind: "pageBreak", id: "page-break" },
      facingTable("even-table"),
      paragraph("even-body", ["Even"]),
    ];
    const options = {
      pageSize: { w: 300, h: 300 },
      margins: { top: 10, bottom: 10, left: 60, right: 20 },
      mirrorMargins: true,
    };
    const measure = (inputs?: Parameters<typeof measureBlocks>[5]) =>
      measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        220,
        NO_FIELD_VALUES,
        options.margins.top,
        {
          pageWidth: options.pageSize.w,
          pageHeight: options.pageSize.h,
          marginLeft: options.margins.left,
          marginRight: options.margins.right,
          marginBottom: options.margins.bottom,
        },
        inputs,
      );
    const result = settleBodyFloatingWrap({
      blocks,
      measures: measure(),
      layout: (measures) => layoutDocument(blocks, measures, options),
      measure,
    });

    expect(
      result.layout.pages.map(
        ({ fragments }) => fragments.find(({ kind }) => kind === "table")?.x,
      ),
    ).toEqual([60, 180]);
    const firstLineOffsets = result.measures.flatMap((entry) =>
      entry.kind === "paragraph" ? [entry.lines.at(0)?.leftOffset ?? 0] : [],
    );
    expect(firstLineOffsets).toEqual([72, 0]);
  });
});

const layOut = (blocks: FlowBlock[], height: number) => {
  const options = {
    pageSize: { w: 300, h: height },
    margins: { top: 10, bottom: 10, left: 40, right: 40 },
  };
  const measure = (wrap?: Parameters<typeof measureBlocks>[5]) =>
    measureBlocks(
      resolveEffectiveParagraphSpacingTree(blocks),
      220,
      NO_FIELD_VALUES,
      10,
      {
        pageWidth: 300,
        pageHeight: height,
        marginLeft: 40,
        marginRight: 40,
        marginBottom: 10,
      },
      wrap,
    );
  return settleBodyFloatingWrap({
    blocks,
    measures: measure(),
    layout: (measures) => layoutDocument(blocks, measures, options),
    measure,
  });
};

test("wraps only preceding lines reached by the top distance of a floating table", () => {
  withFakeTextMeasure(
    () => {
      const result = layOut(
        [
          paragraph("lead", ["First", "Second"]),
          table(10),
          paragraph("anchor", ["Anchor"]),
        ],
        300,
      );
      const lead = result.measures.at(0);
      expect(
        lead?.kind === "paragraph" &&
          lead.lines.map((line) => line.leftOffset ?? 0),
      ).toEqual([0, 72]);
    },
    { charWidth: fixedCharWidth(5) },
  );
});

test.each([60, 72])(
  "a raised table exclusion stops at a natural page break on a %i px sheet",
  (height) => {
    withFakeTextMeasure(
      () => {
        const result = layOut(
          [
            paragraph("first-page", ["First", "Second", "Third"]),
            paragraph("second-page", ["Fourth", "Fifth"]),
            table(50),
            paragraph("anchor", ["Anchor"]),
          ],
          height,
        );
        expect(
          result.layout.pages.at(0)?.fragments.map(({ blockId }) => blockId),
        ).toEqual(["first-page"]);
        // Two lines plus the table end just past 60 px. The shorter
        // sheet moves the float and anchor together to the next page.
        const pages = result.layout.pages;
        const pageOf = (id: string) =>
          pages.findIndex((page) =>
            page.fragments.some((f) => f.blockId === id),
          );
        const anchorPage = pageOf("floating-table");
        expect(anchorPage).toBeGreaterThan(0);
        expect(anchorPage).toBe(
          pageOf("second-page") + (height === 60 ? 1 : 0),
        );
        expect(pageOf("anchor")).toBe(anchorPage);
        const placed = pages[anchorPage]?.fragments.find(
          (f) => f.kind === "table",
        );
        expect(placed?.isFloating).toBe(true);
        const first = result.measures.at(0);
        const second = result.measures.at(1);
        expect(
          first?.kind === "paragraph" &&
            first.lines.map((line) => line.leftOffset ?? 0),
        ).toEqual([0, 0, 0]);
        expect(
          second?.kind === "paragraph" &&
            second.lines.map((line) => line.leftOffset ?? 0),
        ).toEqual(height === 60 ? [0, 0] : [72, 72]);
      },
      { charWidth: fixedCharWidth(5) },
    );
  },
);

test.each([
  { pageHeight: 85, expectedPage: 2, marker: false },
  { pageHeight: 200, expectedPage: 1, marker: false },
  { pageHeight: 85, expectedPage: 2, marker: true },
  { pageHeight: 200, expectedPage: 1, marker: true },
])(
  "a paragraph clears its text box only on the anchor page ($pageHeight, marker $marker)",
  ({ pageHeight, expectedPage, marker }) => {
    withFakeTextMeasure(
      () => {
        const box: TextBoxBlock = {
          kind: "textBox",
          id: "annotation",
          width: 220,
          height: 66,
          content: [],
          wrapType: "square",
          position: {
            horizontal: { relativeTo: "margin", align: "left" },
            vertical: { relativeTo: "paragraph", posOffset: pixelsToEmu(18) },
          },
        };
        Reflect.set(box, Symbol.for("stll.textBoxAnchorBlockId"), "host");
        // A small floating picture in the host ends above the next paragraph.
        const markedHost: ParagraphBlock = {
          ...paragraph("host", ["Anchor"]),
          runs: [
            { kind: "text", text: "Anchor" },
            {
              kind: "image",
              src: "marker.png",
              width: 10,
              height: 4,
              wrapType: "square",
              displayMode: "float",
              distLeft: 0,
              distRight: 0,
              position: {
                horizontal: { relativeTo: "margin", align: "right" },
                vertical: { relativeTo: "paragraph", posOffset: 0 },
              },
            },
          ],
        };
        const blocks = [
          paragraph("lead", ["First", "Second"]),
          marker ? markedHost : paragraph("host", ["Anchor"]),
          box,
          paragraph("following", ["Following"]),
        ];
        const options = {
          pageSize: { w: 300, h: pageHeight },
          margins: { top: 10, bottom: 10, left: 40, right: 40 },
        };
        const measure = (inputs?: Parameters<typeof measureBlocks>[5]) =>
          measureBlocks(
            resolveEffectiveParagraphSpacingTree(blocks),
            220,
            NO_FIELD_VALUES,
            10,
            undefined,
            inputs,
          );
        const { layout, measures } = settleBodyFloatingWrap({
          blocks,
          measures: measure(),
          layout: (bodyMeasures) =>
            layoutDocument(blocks, bodyMeasures, options),
          measure,
        });
        const result = measures.at(-1);
        if (result?.kind !== "paragraph") {
          throw new Error("Missing paragraph measure");
        }
        const clearance = result.lines.at(0)?.floatSkipBefore ?? 0;
        expect(clearance > 0).toBe(expectedPage === 1);
        expect(
          layout.pages.find((page) =>
            page.fragments.some(({ blockId }) => blockId === "following"),
          )?.number,
        ).toBe(expectedPage);
      },
      { charWidth: fixedCharWidth(5) },
    );
  },
);

test("an empty paragraph that ignores table exclusions keeps its ordinary measure", () => {
  withFakeTextMeasure(() => {
    const result = layOut(
      [paragraph("empty", []), table(50), paragraph("anchor", ["Anchor"])],
      300,
    );
    const empty = result.measures.at(0);
    expect(
      empty?.kind === "paragraph" && hasSettledRaisedTableWrap(empty),
    ).toBe(false);
  });
});

test("wraps preceding lines on the left of a wide right-aligned raised table", () => {
  withFakeTextMeasure(
    () => {
      const wideRightTable: TableBlock = {
        ...table(10),
        columnWidths: [130],
        floating: {
          horzAnchor: "text",
          vertAnchor: "text",
          tblpXSpec: "right",
          tblpY: 0,
          topFromText: 10,
          leftFromText: 10,
          rightFromText: 10,
        },
      };
      const result = layOut(
        [
          paragraph("lead", ["First", "Second"]),
          wideRightTable,
          paragraph("anchor", ["Anchor"]),
        ],
        300,
      );
      const lead = result.measures.at(0);
      if (lead?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }
      expect(lead.lines.map((line) => line.leftOffset ?? 0)).toEqual([0, 0]);
      expect(lead.lines.map((line) => line.rightOffset ?? 0)).toEqual([0, 140]);
    },
    { charWidth: fixedCharWidth(5) },
  );
});

type SpacingCase = {
  before: number;
  after: number;
  contextualSpacing: boolean;
};

const SPACING_CASES: readonly SpacingCase[] = [
  { before: 0, after: 0, contextualSpacing: false },
  { before: 12, after: 10, contextualSpacing: false },
  { before: 6.67, after: 13.33, contextualSpacing: false },
  { before: 12, after: 10, contextualSpacing: true },
];

/** Two floating tables with spaced paragraphs around and between them. */
const besideTwoTables = (
  { before, after, contextualSpacing }: SpacingCase,
  order: readonly ("lead" | "left" | "between" | "right" | "beside")[],
) => {
  const words = { lead: 400, between: 30, beside: 150 };
  const body = (id: string, count: number): ParagraphBlock => ({
    kind: "paragraph",
    id,
    runs: [{ kind: "text", text: "word ".repeat(count) }],
    attrs: {
      styleId: "Body",
      contextualSpacing,
      spacing: { before, after, line: 20, lineRule: "exact", lineUnit: "px" },
    },
  });
  const tall = (id: "left" | "right"): TableBlock => ({
    kind: "table",
    id,
    columnWidths: [100],
    rows: [
      {
        height: id === "left" ? 600 : 800,
        heightRule: "exact",
        id: `${id}-row`,
        cells: [
          { id: `${id}-cell`, blocks: [paragraph(`${id}-text`, ["Cell"])] },
        ],
      },
    ],
    floating:
      id === "left"
        ? { horzAnchor: "margin", vertAnchor: "text", tblpXSpec: id, tblpY: 0 }
        : {
            horzAnchor: "margin",
            vertAnchor: "page",
            tblpXSpec: id,
            tblpY: 60,
          },
  });
  const blocks = order.map((entry, index): FlowBlock => {
    if (entry === "left" || entry === "right") return tall(entry);
    return body(entry === "beside" ? entry : `${entry}-${index}`, words[entry]);
  });
  const measure = (wrap?: Parameters<typeof measureBlocks>[5]) =>
    measureBlocks(
      resolveEffectiveParagraphSpacingTree(blocks),
      600,
      NO_FIELD_VALUES,
      50,
      {
        pageWidth: 800,
        pageHeight: 1000,
        marginLeft: 100,
        marginRight: 100,
        marginBottom: 50,
      },
      wrap,
    );
  const result = settleBodyFloatingWrap({
    blocks,
    measures: measure(),
    layout: (measures) =>
      layoutDocument(blocks, measures, {
        pageSize: { w: 800, h: 1000 },
        margins: { top: 50, bottom: 50, left: 100, right: 100 },
      }),
    measure,
  });
  const pageOf = (id: string) =>
    result.layout.pages.findIndex(({ fragments }) =>
      fragments.some(({ blockId }) => blockId === id),
    );
  const beside = result.measures[blocks.findIndex(({ id }) => id === "beside")];
  if (beside?.kind !== "paragraph") throw new Error("Expected a paragraph");
  return {
    pages: { left: pageOf("left"), right: pageOf("right") },
    offsets: beside.lines.map((line) => [
      line.leftOffset ?? 0,
      line.rightOffset ?? 0,
    ]),
    measures: result.measures,
    // What the settled layout's own placements measure.
    again: measure({ tablePlacements: collectTablePlacements(result.layout) }),
  };
};

test.each(SPACING_CASES)(
  "text keeps clear of a table and of one held to the page after it: $before, $after, contextual $contextualSpacing",
  (spacing) => {
    withFakeTextMeasure(
      () => {
        for (const leads of [0, 3]) {
          const result = besideTwoTables(spacing, [
            ...Array.from({ length: leads }, () => "lead" as const),
            "left",
            "between",
            "between",
            "right",
            "beside",
          ]);
          const page = leads === 0 ? 0 : 1;
          expect(result.pages).toEqual({ left: page, right: page });
          expect(result.offsets.length).toBeGreaterThan(5);
          for (const [left, right] of result.offsets) {
            expect(left).toBe(112);
            expect(right).toBe(112);
          }
          expect(result.again).toEqual(result.measures);
        }
      },
      { charWidth: fixedCharWidth(5) },
    );
  },
);

test("a table on an earlier page does not narrow the text of a later one", () => {
  withFakeTextMeasure(
    () => {
      for (const spacing of SPACING_CASES) {
        const result = besideTwoTables(spacing, [
          "left",
          "lead",
          "lead",
          "lead",
          "right",
          "beside",
        ]);
        expect(result.pages).toEqual({ left: 0, right: 1 });
        for (const offsets of result.offsets) {
          expect(offsets).toEqual([0, 112]);
        }
        expect(result.again).toEqual(result.measures);
      }
    },
    { charWidth: fixedCharWidth(5) },
  );
});
