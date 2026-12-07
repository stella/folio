import { describe, expect, test } from "bun:test";

import { layoutDocument } from "./index";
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
