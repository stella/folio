import { describe, expect, test } from "bun:test";

import {
  fragmentBorderEdges,
  paragraphsFormBorderGroup,
} from "../utils/paragraphGrouping";
import { layoutDocument } from "./index";
import { balancedParagraphSectionHeight } from "./sectionLayout";
import type {
  BlockId,
  FlowBlock,
  LayoutOptions,
  Measure,
  ParagraphAttrs,
  ParagraphBlock,
  ParagraphMeasure,
} from "./types";

// A paragraph that starts a page because the flow continues there (overflow,
// a keep-with-next chain moving, or a run-level w:br w:type="page") drops its
// w:spacing/@w:before. A section break keeps it; w:pageBreakBefore keeps it
// unless compatibility settings drop it there too.

const OPTIONS: LayoutOptions = {
  pageSize: { w: 200, h: 120 },
  margins: { top: 10, right: 10, bottom: 10, left: 10 },
  pageGap: 0,
};
const LINE = 10;
const BEFORE = 20;

let nextId = 0;

function para(
  attrs: ParagraphAttrs = {},
  lineCount = 1,
): { block: ParagraphBlock; measure: ParagraphMeasure } {
  const id = nextId++;
  const text = `Lorem ipsum ${id}`;
  const block: ParagraphBlock = {
    kind: "paragraph",
    id,
    runs: [{ kind: "text", text, pmStart: 1, pmEnd: 1 + text.length }],
    attrs,
    pmStart: 1,
    pmEnd: 2 + text.length,
  };
  const lines = Array.from({ length: lineCount }, () => ({
    fromRun: 0,
    fromChar: 0,
    toRun: 0,
    toChar: 0,
    width: 100,
    ascent: LINE * 0.8,
    descent: LINE * 0.2,
    lineHeight: LINE,
  }));
  return {
    block,
    measure: { kind: "paragraph", lines, totalHeight: LINE * lineCount },
  };
}

// Ten single-line paragraphs: 100 of the 100 available points.
const fillPage = (count = 10) => Array.from({ length: count }, () => para());

function layout(
  items: { block: FlowBlock; measure: Measure }[],
  options: Partial<LayoutOptions> = {},
) {
  return layoutDocument(
    items.map((item) => item.block),
    items.map((item) => item.measure),
    { ...OPTIONS, ...options },
  );
}

function firstFragmentY(
  result: ReturnType<typeof layoutDocument>,
  blockId: BlockId,
): { page: number; y: number } {
  for (const page of result.pages) {
    const fragment = page.fragments.find(
      (candidate) =>
        candidate.kind === "paragraph" && candidate.blockId === blockId,
    );
    if (fragment) {
      return { page: page.number, y: fragment.y };
    }
  }
  throw new Error(`block ${blockId} was not laid out`);
}

const pageBreak = (): { block: FlowBlock; measure: Measure } => ({
  block: { kind: "pageBreak", id: nextId++ },
  measure: { kind: "pageBreak" },
});

describe("w:spacing/@w:before at the top of a page", () => {
  test("drops when the paragraph overflows onto a new page", () => {
    const marked = para({ spacing: { before: BEFORE } });
    const result = layout([...fillPage(), marked]);

    expect(firstFragmentY(result, marked.block.id)).toEqual({ page: 2, y: 10 });
  });

  test("drops when only the leading spacing does not fit", () => {
    const marked = para({ spacing: { before: BEFORE } });
    const result = layout([...fillPage(9), marked]);

    expect(firstFragmentY(result, marked.block.id)).toEqual({ page: 2, y: 10 });
  });

  test("drops when a keep-with-next chain moves to a new page", () => {
    const head = para({ spacing: { before: BEFORE }, keepNext: true });
    const tail = para({}, 2);
    const result = layout([...fillPage(8), head, tail]);

    expect(firstFragmentY(result, head.block.id)).toEqual({ page: 2, y: 10 });
  });

  test("drops after a run-level page break", () => {
    const marked = para({ spacing: { before: BEFORE } });
    const result = layout([...fillPage(2), pageBreak(), marked]);

    expect(firstFragmentY(result, marked.block.id)).toEqual({ page: 2, y: 10 });
  });

  test("keeps it on a page opened by w:pageBreakBefore", () => {
    const marked = para({ spacing: { before: BEFORE }, pageBreakBefore: true });
    const result = layout([...fillPage(2), marked]);

    expect(firstFragmentY(result, marked.block.id)).toEqual({
      page: 2,
      y: 10 + BEFORE,
    });
  });

  test("drops it on a page opened by w:pageBreakBefore when compatibility says so", () => {
    const marked = para({ spacing: { before: BEFORE }, pageBreakBefore: true });
    const result = layout([...fillPage(2), marked], {
      paragraphStartBreakSpacing: "drop",
    });

    expect(firstFragmentY(result, marked.block.id)).toEqual({ page: 2, y: 10 });
  });

  test("keeps it at the start of a section on a new page", () => {
    const marked = para({ spacing: { before: BEFORE } });
    const result = layout([
      ...fillPage(2),
      {
        block: {
          kind: "sectionBreak",
          id: nextId++,
          type: "nextPage",
          pageSize: OPTIONS.pageSize,
          margins: OPTIONS.margins,
        },
        measure: { kind: "sectionBreak" },
      },
      marked,
    ]);

    expect(firstFragmentY(result, marked.block.id)).toEqual({
      page: 2,
      y: 10 + BEFORE,
    });
  });

  test("keeps it at the start of the document", () => {
    const marked = para({ spacing: { before: BEFORE } });
    const result = layout([marked]);

    expect(firstFragmentY(result, marked.block.id)).toEqual({
      page: 1,
      y: 10 + BEFORE,
    });
  });
});

describe("paragraph borders in body flow", () => {
  const borders = {
    top: { width: 1, space: 3 },
    bottom: { width: 2, space: 4 },
  };

  test("reserves the outer edges once around matching paragraphs", () => {
    const first = para({ borders });
    const second = para({ borders });
    const after = para();
    const result = layout([first, second, after]);
    expect(firstFragmentY(result, first.block.id)).toEqual({ page: 1, y: 14 });
    expect(firstFragmentY(result, second.block.id)).toEqual({ page: 1, y: 24 });
    expect(firstFragmentY(result, after.block.id)).toEqual({ page: 1, y: 40 });
  });

  test("keeps distinct edges outside collapsed paragraph spacing", () => {
    const first = para({ borders, spacing: { after: 8 } });
    const second = para({
      borders,
      indent: { left: 15 },
      spacing: { before: 5 },
    });
    const result = layout([first, second]);
    expect(firstFragmentY(result, second.block.id)).toEqual({ page: 1, y: 42 });
  });

  test("reserves the bottom edge of a single-line keep-with-next anchor", () => {
    const heading = para({ keepNext: true });
    const body = para({ borders: { bottom: borders.bottom } });
    const result = layout([...fillPage(8), heading, body]);
    expect(firstFragmentY(result, heading.block.id)).toEqual({
      page: 2,
      y: 10,
    });
    expect(firstFragmentY(result, body.block.id)).toEqual({ page: 2, y: 20 });
  });

  test("keeps the bottom edge with the final line across a page break", () => {
    const body = para(
      { borders: { bottom: borders.bottom }, widowControl: false },
      3,
    );
    const after = para();
    const result = layout([...fillPage(7), body, after]);
    expect(firstFragmentY(result, body.block.id)).toEqual({ page: 1, y: 80 });
    expect(firstFragmentY(result, after.block.id)).toEqual({ page: 2, y: 26 });
  });
});

describe("paragraph border continuity", () => {
  const borders = { top: { width: 2 }, bottom: { width: 3 } };
  test("keeps the edges of an empty paragraph in flow", () => {
    const after = para();
    const result = layout([para({ borders }, 0), after]);
    expect(firstFragmentY(result, after.block.id)).toEqual({ page: 1, y: 15 });
  });
  test("does not paint outer edges between matching paragraphs on different pages", () => {
    const result = layout([
      ...fillPage(8),
      para({ borders }),
      para({ borders }),
    ]);
    const edges = result.pages.flatMap((page) =>
      page.fragments.flatMap((fragment) =>
        fragment.kind === "paragraph" && fragment.borderGroup
          ? [
              {
                page: page.number,
                edges: fragmentBorderEdges(fragment, borders),
              },
            ]
          : [],
      ),
    );
    expect(edges).toEqual([
      { page: 1, edges: { top: borders.top } },
      { page: 2, edges: { bottom: borders.bottom } },
    ]);
  });
  test("starts a new border group after an authored page break", () => {
    const second = para({ borders, pageBreakBefore: true });
    const first = para({ borders });
    expect(paragraphsFormBorderGroup(first.block, second.block)).toBe(false);
    const result = layout([first, second]);
    expect(firstFragmentY(result, second.block.id)).toEqual({ page: 2, y: 12 });
  });

  test("refits all lines when the top border moves the opening line", () => {
    const body = para({ borders, widowControl: false }, 3);
    const result = layout([...fillPage(9), body]);
    const fragments = result.pages.flatMap((page) =>
      page.fragments.filter((f) => f.blockId === body.block.id),
    );
    expect(fragments).toHaveLength(1);
    expect(fragments[0]).toMatchObject({
      fromLine: 0,
      toLine: 3,
      y: 12,
      height: 30,
    });
    expect(
      fragmentBorderEdges(
        { continuesFromPrev: true },
        { ...borders, between: { width: 1 } },
      ),
    ).toEqual({ bottom: borders.bottom });
  });

  test("balances bordered paragraphs by the same height they occupy", () => {
    for (const lines of [0, 1, 2]) {
      const items = Array.from({ length: 4 }, (_, index) =>
        para({ borders, indent: { left: index * 10 } }, lines),
      );
      const height = balancedParagraphSectionHeight({
        blocks: items.map((item) => item.block),
        measures: items.map((item) => item.measure),
        startIndex: 0,
        endIndex: items.length,
        incomingSpacing: 0,
        columnCount: 2,
        availableHeight: 100,
      });
      expect(height).toBeCloseTo(2 * (lines * LINE + 5), 2);
    }
  });
});

test("page-start leading reduces only the first advance of a fixed or minimum paragraph", () => {
  for (const [lineRule, reduction] of [
    ["exact", 19.2],
    ["atLeast", 27.2],
    ["auto", 0],
  ] as const) {
    const first = para({ spacing: { lineRule, line: 40, lineUnit: "px" } }, 2);
    first.measure.lines = first.measure.lines.map((line) => ({
      ...line,
      ascent: 32,
      descent: 8,
      lineHeight: 40,
    }));
    first.measure.totalHeight = 80;
    const second = para();
    const options = {
      margins: { top: 50, left: 10, right: 10, bottom: 10 },
      pageSize: { w: 200, h: 160 },
    };
    const regular = layout([first, second], options);
    const suppressed = layout([first, second], {
      ...options,
      suppressTopSpacing: true,
    });
    const page = suppressed.pages.at(0);
    expect(page?.fragments.at(0)?.y).toBeCloseTo(50 - reduction);
    expect(page?.fragments.at(1)?.y).toBeCloseTo(130 - reduction);
    const carrier = para(
      { suppressEmptyParagraphHeight: true, collapsedHiddenMark: true },
      0,
    );
    const anchored = layout([carrier, first, second], {
      ...options,
      suppressTopSpacing: true,
    }).pages.at(0);
    expect(anchored?.fragments.at(0)).toMatchObject({
      paginationRole: "empty-carrier",
      height: 0,
    });
    expect(anchored?.fragments.at(1)?.y).toBeCloseTo(50 - reduction);
    expect(anchored?.fragments.at(2)?.y).toBeCloseTo(130 - reduction);
    expect(regular.pages.at(0)?.fragments.at(1)?.y).toBeCloseTo(130);
  }
});
