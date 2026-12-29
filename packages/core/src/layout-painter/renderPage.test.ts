import { describe, expect, test } from "bun:test";

import { withFakeTextMeasure as withFakeCanvasTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { clearAllCaches } from "../layout-engine/measure/cache";
import { resetCanvasContext } from "../layout-engine/measure/measureContainer";
import { DEFAULT_FONT_FAMILY } from "../layout-engine/measure/measureHelpers";
import { DEFAULT_TEXTBOX_MARGINS } from "../layout-engine/types";
import type {
  FieldRun,
  HeaderFooterContent,
  ImageRun,
  Page,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableFragment,
  TableMeasure,
  TextBoxBlock,
  TextBoxMeasure,
} from "../layout-engine/types";
import { resolveFontFamily } from "../utils/fontResolver";
import {
  collectByClass,
  collectPmAnchors,
  fakeDocument,
  FakeElement,
  findByClass,
} from "./__tests__/fakeDom";
import { testPageFields } from "./__tests__/testPageFields";
import type { BlockLookup } from "./index";
import {
  applySectionHeaderFooterOptions,
  computePageFingerprint,
  floatingTableReservesBand,
  getDefaultPageFontFamily,
  renderFootnoteArea,
  renderPage,
} from "./renderPage";
import type { FootnoteRenderItem } from "./renderPage";
import { PARAGRAPH_CLASS_NAMES } from "./renderParagraph";

describe("floating table wrap zones", () => {
  test("reserves a top-and-bottom band when neither side can hold text", () => {
    expect(
      floatingTableReservesBand({
        contentX: 0,
        tableWidth: 577,
        contentWidth: 578,
        distLeft: 12,
        distRight: 12,
      }),
    ).toBe(true);
    expect(
      floatingTableReservesBand({
        contentX: 0,
        tableWidth: 300,
        contentWidth: 578,
        distLeft: 12,
        distRight: 12,
      }),
    ).toBe(false);
  });

  test("wraps column paragraphs within their column frame and leaves sibling columns untouched", () => {
    withFakeTextMeasure(() => {
      const tableBlock: TableBlock = {
        kind: "table",
        id: "col-float-table",
        columnWidths: [100],
        floating: {
          vertAnchor: "text",
          leftFromText: 12,
          rightFromText: 12,
          topFromText: 0,
          bottomFromText: 0,
        },
        rows: [
          {
            id: "r1",
            cells: [
              {
                id: "c1",
                blocks: [],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
            ],
          },
        ],
      };
      const tableMeasure: TableMeasure = {
        kind: "table",
        rows: [{ cells: [{ blocks: [], width: 100, height: 40 }], height: 40 }],
        columnWidths: [100],
        totalWidth: 100,
        totalHeight: 40,
      };
      const col1Block: ParagraphBlock = {
        kind: "paragraph",
        id: "col-1-p",
        runs: [{ kind: "text", text: "alpha" }],
      };
      const col1Measure: ParagraphMeasure = {
        kind: "paragraph",
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 0,
            toChar: 5,
            width: 25,
            ascent: 8,
            descent: 2,
            lineHeight: 12,
            leftOffset: 0,
            rightOffset: 152,
          },
        ],
        totalHeight: 12,
      };
      const col2Block: ParagraphBlock = {
        kind: "paragraph",
        id: "col-2-p",
        runs: [{ kind: "text", text: "beta" }],
      };
      const col2Measure: ParagraphMeasure = {
        kind: "paragraph",
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 0,
            toChar: 4,
            width: 20,
            ascent: 8,
            descent: 2,
            lineHeight: 12,
          },
        ],
        totalHeight: 12,
      };

      const twoColumnPage: Page = {
        number: 1,
        logicalNumber: 1,
        margins: { top: 72, right: 72, bottom: 72, left: 72 },
        size: { w: 644, h: 1056 },
        fragments: [
          {
            kind: "table",
            blockId: tableBlock.id,
            isFloating: true,
            x: 152,
            y: 72,
            width: 100,
            height: 40,
            fromRow: 0,
            toRow: 1,
          },
          {
            kind: "paragraph",
            blockId: col1Block.id,
            x: 72,
            y: 72,
            width: 220,
            height: 12,
            fromLine: 0,
            toLine: 1,
          },
          {
            kind: "paragraph",
            blockId: col2Block.id,
            x: 352,
            y: 72,
            width: 220,
            height: 12,
            fromLine: 0,
            toLine: 1,
          },
        ],
      };

      const blockLookup: BlockLookup = new Map();
      blockLookup.set(String(tableBlock.id), {
        block: tableBlock,
        measure: tableMeasure,
      });
      blockLookup.set(String(col1Block.id), {
        block: col1Block,
        measure: col1Measure,
      });
      blockLookup.set(String(col2Block.id), {
        block: col2Block,
        measure: col2Measure,
      });
      const rendered = renderPage(
        twoColumnPage,
        { ...testPageFields(), section: "body" },
        { document: fakeDocument, blockLookup },
      );
      if (!(rendered instanceof FakeElement))
        throw new Error("Missing test page");

      const paragraphs = collectByClass(rendered, "layout-paragraph");
      const col1Line = findByClass(
        paragraphs.find((el) => el.dataset["blockId"] === "col-1-p")!,
        "layout-line",
      );
      const col2Line = findByClass(
        paragraphs.find((el) => el.dataset["blockId"] === "col-2-p")!,
        "layout-line",
      );

      // Exclusion [68, 192] in a 220px column leaves 68px on the left vs 28px on the right.
      expect(col1Line?.style["marginLeft"]).toBe("0px");
      expect(col1Line?.style["marginRight"]).toBe("152px");
      expect(col1Line?.style["width"]).toBe("68px");

      expect(col2Line?.style["marginLeft"]).toBeUndefined();
      expect(col2Line?.style["marginRight"]).toBeUndefined();
      expect(col2Line).toBeDefined();
    });
  });

  test.each([true, false])("field beside table, floating %s", (floating) => {
    withFakeTextMeasure(() => {
      const tableBlock: TableBlock = {
        kind: "table",
        id: "field-float-table",
        columnWidths: [100],
        floating: {
          vertAnchor: "text",
          leftFromText: 12,
          rightFromText: 12,
          topFromText: 0,
          bottomFromText: 0,
        },
        rows: [
          {
            id: "r1",
            cells: [
              {
                id: "c1",
                blocks: [],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
            ],
          },
        ],
      };
      const tableMeasure: TableMeasure = {
        kind: "table",
        rows: [{ cells: [{ blocks: [], width: 100, height: 40 }], height: 40 }],
        columnWidths: [100],
        totalWidth: 100,
        totalHeight: 40,
      };
      const pageField: FieldRun = {
        kind: "field",
        fieldType: "PAGE",
        fallback: "9",
        pmStart: 6,
        pmEnd: 7,
      };
      const paragraphBlock: ParagraphBlock = {
        kind: "paragraph",
        id: "field-float-p",
        runs: [{ kind: "text", text: "Page " }, pageField],
      };
      // Layout evaluated the body field for page 2, where its line landed.
      const paragraphMeasure: ParagraphMeasure = {
        kind: "paragraph",
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 1,
            toChar: 1,
            width: 30,
            ascent: 8,
            descent: 2,
            lineHeight: 12,
            fieldText: new Map([[1, { type: "fixed", text: "2" }]]),
          },
        ],
        totalHeight: 12,
      };
      const secondPage: Page = {
        number: 2,
        logicalNumber: 2,
        margins: { top: 72, right: 72, bottom: 72, left: 72 },
        size: { w: 644, h: 1056 },
        fragments: [
          {
            kind: "table",
            blockId: tableBlock.id,
            ...(floating ? { isFloating: true } : {}),
            x: 472,
            y: 72,
            width: 100,
            height: 40,
            fromRow: 0,
            toRow: 1,
          },
          {
            kind: "paragraph",
            blockId: paragraphBlock.id,
            x: 72,
            y: 72,
            width: 500,
            height: 12,
            fromLine: 0,
            toLine: 1,
          },
        ],
      };
      const blockLookup: BlockLookup = new Map();
      blockLookup.set(String(tableBlock.id), {
        block: tableBlock,
        measure: tableMeasure,
      });
      blockLookup.set(String(paragraphBlock.id), {
        block: paragraphBlock,
        measure: paragraphMeasure,
      });

      const rendered = renderPage(
        secondPage,
        {
          ...testPageFields({ pageNumber: 2, totalPages: 2 }),
          section: "body",
        },
        { document: fakeDocument, blockLookup },
      );
      if (!(rendered instanceof FakeElement))
        throw new Error("Missing test page");
      const line = findByClass(
        collectByClass(rendered, "layout-paragraph").find(
          (el) => el.dataset["blockId"] === "field-float-p",
        )!,
        "layout-line",
      );

      // Only a whole float calls for remeasurement.
      expect(line?.style["marginRight"]).toBe(floating ? "112px" : undefined);
      expect(line?.textContent).toBe("Page 2");
    });
  });
});

describe("header/footer inline picture paper clipping", () => {
  test("lets an oversized header picture reach paper before clipping", () => {
    const image: ImageRun = {
      kind: "image",
      src: "data:image/png;base64,",
      width: 800,
      height: 30,
      pmStart: 1,
      pmEnd: 2,
    };
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "wide-header-picture",
      runs: [image],
    };
    const measure: ParagraphMeasure = {
      kind: "paragraph",
      lines: [
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 1,
          width: 800,
          ascent: 30,
          descent: 0,
          lineHeight: 30,
        },
      ],
      totalHeight: 30,
    };
    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        headerContent: { blocks: [block], measures: [measure], height: 30 },
      },
    ) as unknown as FakeElement;
    const header = findByClass(pageElement, "layout-page-header");
    if (header === undefined) {
      throw new Error("Expected header container");
    }
    const imageElement = findByClass(header, PARAGRAPH_CLASS_NAMES.image);

    expect(header?.style["overflowY"]).not.toBe("clip");
    expect(imageElement?.style["width"]).toBe("800px");
    expect(imageElement?.parent?.style["clipPath"]).toBe(
      "inset(0px 56px 0px 0px)",
    );
  });

  test("clips negative-indent body pictures at the physical paper edges", () => {
    const image: ImageRun = {
      kind: "image",
      src: "data:image/png;base64,",
      width: 900,
      height: 30,
      pmStart: 1,
      pmEnd: 2,
    };
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "wide-body-picture",
      attrs: { alignment: "center", indent: { left: -100 } },
      runs: [image],
    };
    const measure: ParagraphMeasure = {
      kind: "paragraph",
      lines: [
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 1,
          width: 900,
          ascent: 30,
          descent: 0,
          lineHeight: 30,
        },
      ],
      totalHeight: 30,
    };
    const bodyPage: Page = {
      ...page,
      fragments: [
        {
          kind: "paragraph",
          blockId: block.id,
          x: page.margins.left,
          y: page.margins.top,
          width: page.size.w - page.margins.left - page.margins.right,
          height: 30,
          fromLine: 0,
          toLine: 1,
        },
      ],
    };
    const pageElement = renderPage(
      bodyPage,
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        blockLookup: new Map([[String(block.id), { block, measure }]]),
      },
    ) as unknown as FakeElement;
    const imageElement = findByClass(pageElement, PARAGRAPH_CLASS_NAMES.image);

    expect(pageElement.style["overflow"]).toBe("hidden");
    expect(imageElement?.style["width"]).toBe("900px");
    expect(imageElement?.parent?.style["clipPath"]).toBe(
      "inset(0px 56px 0px 28px)",
    );
  });
});

function withFakeTextMeasure(runTest: () => void): void {
  const originalDocument = globalThis.document;
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: fakeDocument,
  });
  clearAllCaches();
  resetCanvasContext();

  try {
    withFakeCanvasTextMeasure(runTest);
  } finally {
    resetCanvasContext();
    clearAllCaches();
    Object.defineProperty(globalThis, "document", {
      configurable: true,
      value: originalDocument,
    });
  }
}

const page: Page = {
  number: 1,
  logicalNumber: 1,
  margins: { top: 72, right: 72, bottom: 72, left: 72 },
  size: { w: 816, h: 1056 },
  fragments: [
    {
      kind: "paragraph",
      blockId: "p1",
      x: 72,
      y: 72,
      width: 672,
      height: 24,
      fromLine: 0,
      toLine: 1,
      pmStart: 1,
      pmEnd: 12,
    },
  ],
};

describe("page margin guides", () => {
  test("renders the effective content boundary without intercepting input", () => {
    const rendered = renderPage(
      {
        ...page,
        fragments: [],
        margins: { top: 36, right: 54, bottom: 72, left: 90 },
      },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        showMarginGuides: true,
        marginGuideColor: "rgb(12, 34, 56)",
      },
    ) as unknown as FakeElement;

    const guide = findByClass(rendered, "layout-page-margin-guide");
    expect(guide?.style["top"]).toBe("36px");
    expect(guide?.style["right"]).toBe("54px");
    expect(guide?.style["bottom"]).toBe("72px");
    expect(guide?.style["left"]).toBe("90px");
    expect(guide?.style["border"]).toBe("1px dashed rgb(12, 34, 56)");
    expect(guide?.style["pointerEvents"]).toBe("none");
  });

  test("omits the overlay by default", () => {
    const rendered = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      { document: fakeDocument },
    ) as unknown as FakeElement;

    expect(findByClass(rendered, "layout-page-margin-guide")).toBeUndefined();
  });
});

function blockWithComment(commentId?: number): ParagraphBlock {
  return {
    kind: "paragraph",
    id: "p1",
    runs: [
      {
        kind: "text",
        text: "commented",
        pmStart: 1,
        pmEnd: 10,
        ...(commentId !== undefined ? { commentIds: [commentId] } : {}),
      },
    ],
  };
}

function lookup(block: ParagraphBlock): BlockLookup {
  return new Map([
    [
      "p1",
      { block, measure: { kind: "paragraph", lines: [], totalHeight: 0 } },
    ],
  ]);
}

function headerFooterTextContent(text: string): HeaderFooterContent {
  const block: ParagraphBlock = {
    kind: "paragraph",
    id: `hf-${text}`,
    runs: [{ kind: "text", text }],
  };
  const measure: ParagraphMeasure = {
    kind: "paragraph",
    lines: [
      {
        fromRun: 0,
        fromChar: 0,
        toRun: 0,
        toChar: text.length,
        width: text.length * 5,
        ascent: 8,
        descent: 2,
        lineHeight: 12,
      },
    ],
    totalHeight: 12,
  };
  return {
    blocks: [block],
    measures: [measure],
    height: 12,
  };
}

function textBoxMeasure(width: number, height: number): TextBoxMeasure {
  return {
    kind: "textBox",
    width,
    height,
    cornerRadius: 0,
    contentInsets: DEFAULT_TEXTBOX_MARGINS,
    innerMeasures: [],
  };
}

describe("render page fingerprint", () => {
  test("changes when a paragraph rebreaks over the same lines and height", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p1",
      runs: [{ kind: "text", text: "one two three", pmStart: 1, pmEnd: 14 }],
    };
    const brokenAfter = (toChar: number, width: number): BlockLookup =>
      new Map([
        [
          "p1",
          {
            block,
            measure: {
              kind: "paragraph",
              lines: [
                {
                  fromRun: 0,
                  fromChar: 0,
                  toRun: 0,
                  toChar,
                  width,
                  ascent: 8,
                  descent: 2,
                  lineHeight: 12,
                },
                {
                  fromRun: 0,
                  fromChar: toChar,
                  toRun: 0,
                  toChar: 13,
                  width: 30,
                  ascent: 8,
                  descent: 2,
                  lineHeight: 12,
                },
              ],
              totalHeight: 24,
            },
          },
        ],
      ]);
    const twoLines: Page = {
      ...page,
      fragments: page.fragments.map((fragment) =>
        fragment.kind === "paragraph"
          ? { ...fragment, fromLine: 0, toLine: 2 }
          : fragment,
      ),
    };

    expect(computePageFingerprint(twoLines, brokenAfter(4, 20))).not.toBe(
      computePageFingerprint(twoLines, brokenAfter(8, 40)),
    );
    expect(computePageFingerprint(twoLines, brokenAfter(4, 20))).toBe(
      computePageFingerprint(twoLines, brokenAfter(4, 20)),
    );
  });

  test("changes when a note on the page changes with the same height", () => {
    const noteWith = (text: string): FootnoteRenderItem => ({
      noteId: 1,
      displayNumber: "1",
      content: {
        blocks: [
          {
            kind: "paragraph",
            id: "note",
            runs: [{ kind: "text", text }],
            attrs: {},
          },
        ],
        measures: [],
        height: 20,
      },
    });
    expect(computePageFingerprint(page, undefined, [noteWith("one")])).not.toBe(
      computePageFingerprint(page, undefined, [noteWith("two")]),
    );
  });

  test("changes when the authored page number changes", () => {
    expect(computePageFingerprint(page)).not.toBe(
      computePageFingerprint({ ...page, logicalNumber: 13 }),
    );
  });

  test("changes when the authored margin frame changes without changing effective margins", () => {
    const withAuthoredMargins = {
      ...page,
      authoredMargins: { top: 72, right: 72, bottom: 72, left: 72 },
    };

    expect(computePageFingerprint(withAuthoredMargins)).not.toBe(
      computePageFingerprint({
        ...withAuthoredMargins,
        authoredMargins: { ...withAuthoredMargins.authoredMargins, bottom: 96 },
      }),
    );
  });

  test("changes when a header or footer distance changes", () => {
    expect(computePageFingerprint(page)).not.toBe(
      computePageFingerprint({
        ...page,
        margins: { ...page.margins, header: 48 },
      }),
    );
  });

  test("changes when comment annotations change without layout geometry changing", () => {
    expect(computePageFingerprint(page, lookup(blockWithComment()))).not.toBe(
      computePageFingerprint(page, lookup(blockWithComment(123))),
    );
  });

  test("changes when a text run gains a bold mark without layout geometry changing", () => {
    const plain: ParagraphBlock = {
      kind: "paragraph",
      id: "p1",
      runs: [{ kind: "text", text: "hello", pmStart: 1, pmEnd: 6 }],
    };
    const bolded: ParagraphBlock = {
      kind: "paragraph",
      id: "p1",
      runs: [{ kind: "text", text: "hello", pmStart: 1, pmEnd: 6, bold: true }],
    };
    expect(computePageFingerprint(page, lookup(plain))).not.toBe(
      computePageFingerprint(page, lookup(bolded)),
    );
  });

  test("changes when highlighted text switches to exact spacing at the same height", () => {
    const highlighted = (lineRule: "atLeast" | "exact"): ParagraphBlock => ({
      kind: "paragraph",
      id: "p1",
      attrs: { spacing: { lineRule, line: 48, lineUnit: "px" } },
      runs: [
        {
          kind: "text",
          text: "hello",
          highlight: "#FFFF00",
          pmStart: 1,
          pmEnd: 6,
        },
      ],
    });
    expect(computePageFingerprint(page, lookup(highlighted("exact")))).not.toBe(
      computePageFingerprint(page, lookup(highlighted("atLeast"))),
    );
  });

  test("changes when run text content changes without layout geometry changing", () => {
    const before: ParagraphBlock = {
      kind: "paragraph",
      id: "p1",
      runs: [{ kind: "text", text: "hello", pmStart: 1, pmEnd: 6 }],
    };
    const after: ParagraphBlock = {
      kind: "paragraph",
      id: "p1",
      runs: [{ kind: "text", text: "world", pmStart: 1, pmEnd: 6 }],
    };
    expect(computePageFingerprint(page, lookup(before))).not.toBe(
      computePageFingerprint(page, lookup(after)),
    );
  });

  test("changes when a field instruction changes without layout geometry changing", () => {
    const field = (instruction: string): FieldRun => ({
      kind: "field",
      fieldType: "OTHER",
      instruction,
      fallback: "cached",
      pmStart: 1,
      pmEnd: 2,
    });
    const before: ParagraphBlock = {
      kind: "paragraph",
      id: "p1",
      runs: [field("REF _A")],
    };
    const after: ParagraphBlock = {
      kind: "paragraph",
      id: "p1",
      runs: [field("REF _B")],
    };

    expect(computePageFingerprint(page, lookup(before))).not.toBe(
      computePageFingerprint(page, lookup(after)),
    );
  });

  test("changes when split table fragment metadata changes", () => {
    const fragment: TableFragment = {
      kind: "table",
      blockId: "t1",
      x: 72,
      y: 72,
      width: 300,
      height: 80,
      fromRow: 1,
      toRow: 2,
      headerRowCount: 1,
      continuesFromPrev: true,
      continuesOnNext: true,
      topClip: 40,
      bottomClip: 120,
    };
    const tablePage: Page = { ...page, fragments: [fragment] };

    expect(computePageFingerprint(tablePage)).not.toBe(
      computePageFingerprint({
        ...tablePage,
        fragments: [{ ...fragment, topClip: 60 }],
      }),
    );
    expect(computePageFingerprint(tablePage)).not.toBe(
      computePageFingerprint({
        ...tablePage,
        fragments: [{ ...fragment, bottomClip: 100 }],
      }),
    );
    expect(computePageFingerprint(tablePage)).not.toBe(
      computePageFingerprint({
        ...tablePage,
        fragments: [{ ...fragment, headerRowCount: 2 }],
      }),
    );
    expect(computePageFingerprint(tablePage)).not.toBe(
      computePageFingerprint({
        ...tablePage,
        fragments: [{ ...fragment, continuesOnNext: false }],
      }),
    );
  });
});

describe("page font fallback", () => {
  test("uses the same unspecified-font fallback as text measurement", () => {
    expect(getDefaultPageFontFamily()).toBe(
      resolveFontFamily(DEFAULT_FONT_FAMILY).cssFallback,
    );
    expect(
      getDefaultPageFontFamily().startsWith('"Times New Roman", Tinos'),
    ).toBe(true);
  });
});

describe("floating text box render zones", () => {
  test("does not apply a page-pinned band to earlier fragments", () => {
    withFakeTextMeasure(() => {
      const before: ParagraphBlock = {
        kind: "paragraph",
        id: "before",
        runs: [{ kind: "text", text: "before" }],
      };
      const after: ParagraphBlock = {
        kind: "paragraph",
        id: "after",
        runs: [{ kind: "text", text: "after" }],
      };
      const band: TextBoxBlock = {
        kind: "textBox",
        id: "band",
        width: 300,
        height: 80,
        content: [],
        wrapType: "topAndBottom",
        position: { vertical: { relativeTo: "margin", posOffset: 0 } },
      };
      const paragraphMeasure: ParagraphMeasure = {
        kind: "paragraph",
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 0,
            toChar: 6,
            width: 30,
            ascent: 8,
            descent: 2,
            lineHeight: 10,
          },
        ],
        totalHeight: 10,
      };
      const bandMeasure: TextBoxMeasure = {
        kind: "textBox",
        width: 300,
        height: 80,
        cornerRadius: 0,
        contentInsets: DEFAULT_TEXTBOX_MARGINS,
        innerMeasures: [],
      };
      const rendered = renderPage(
        {
          ...page,
          fragments: [
            {
              kind: "paragraph",
              blockId: "before",
              x: 72,
              y: 72,
              width: 672,
              height: 10,
              fromLine: 0,
              toLine: 1,
            },
            {
              kind: "textBox",
              blockId: "band",
              x: 72,
              y: 72,
              width: 300,
              height: 80,
            },
            {
              kind: "paragraph",
              blockId: "after",
              x: 72,
              y: 72,
              width: 672,
              height: 10,
              fromLine: 0,
              toLine: 1,
            },
          ],
        },
        { ...testPageFields(), section: "body" },
        {
          document: fakeDocument,
          blockLookup: new Map([
            ["before", { block: before, measure: paragraphMeasure }],
            ["band", { block: band, measure: bandMeasure }],
            ["after", { block: after, measure: paragraphMeasure }],
          ]),
        },
      ) as unknown as FakeElement;

      const paragraphs = collectByClass(rendered, "layout-paragraph");
      const beforeLine = findByClass(
        paragraphs.find((el) => el.dataset["blockId"] === "before")!,
        "layout-line",
      );
      const afterLine = findByClass(
        paragraphs.find((el) => el.dataset["blockId"] === "after")!,
        "layout-line",
      );

      expect(beforeLine?.style["marginTop"]).toBeUndefined();
      expect(afterLine?.style["marginTop"]).toBe("80px");
    });
  });
});

describe("header and footer rendering", () => {
  test("preserves authored header and footer colors", () => {
    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      { document: fakeDocument },
    );

    expect(
      findByClass(pageElement as unknown as FakeElement, "layout-page-header")
        ?.style["opacity"],
    ).toBeUndefined();
    expect(
      findByClass(pageElement as unknown as FakeElement, "layout-page-footer")
        ?.style["opacity"],
    ).toBeUndefined();
  });

  test.each([
    { policy: undefined, expectedLeft: "24px" },
    { policy: { type: "legacy" } as const, expectedLeft: "17px" },
  ])(
    "places an inline header table by the document's w:tblInd policy",
    ({ policy, expectedLeft }) => {
      const block: TableBlock = {
        kind: "table",
        id: "hf-table",
        indent: 24,
        ...(policy ? { indentCompatibility: policy } : {}),
        rows: [
          {
            id: "hf-row",
            cells: [
              {
                id: "hf-cell",
                blocks: [],
                padding: { top: 0, right: 7, bottom: 0, left: 7 },
              },
            ],
          },
        ],
        columnWidths: [200],
      };
      const measure: TableMeasure = {
        kind: "table",
        rows: [{ cells: [{ blocks: [], width: 200, height: 20 }], height: 20 }],
        columnWidths: [200],
        totalWidth: 200,
        totalHeight: 20,
      };
      const content: HeaderFooterContent = {
        blocks: [block],
        measures: [measure],
        height: 20,
      };

      const pageElement = renderPage(
        { ...page, fragments: [] },
        { ...testPageFields(), section: "body" },
        { document: fakeDocument, headerContent: content },
      ) as unknown as FakeElement;

      expect(findByClass(pageElement, "layout-table")?.style["left"]).toBe(
        expectedLeft,
      );
    },
  );

  test("keeps horizontal paragraph rule endpoints visible outside the text band", () => {
    const content: HeaderFooterContent = {
      blocks: [
        {
          kind: "paragraph",
          id: "header-rule",
          attrs: {
            borders: {
              bottom: { width: 1 / 3, style: "solid", color: "#000000" },
            },
          },
          runs: [{ kind: "text", text: "Header" }],
        },
      ],
      measures: [{ kind: "paragraph", lines: [], totalHeight: 16 }],
      height: 16,
      visualTop: 0,
      visualBottom: 16,
    };
    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      { document: fakeDocument, headerContent: content },
    ) as unknown as FakeElement;
    const header = findByClass(pageElement, "layout-page-header");
    const rule = findByClass(pageElement, "layout-paragraph-border");

    expect(header?.style["overflowY"]).toBe("clip");
    expect(header?.style["overflowX"]).toBe("visible");
    expect(header?.style["overflowClipMargin"]).toBe("2px");
    expect(rule?.style["left"]).toBe("-2px");
    expect(rule?.style["right"]).toBe("-2px");
  });

  test("ignores even footers unless odd/even headers are enabled", () => {
    const pageOptions = {};
    const applied = applySectionHeaderFooterOptions(
      {
        ...page,
        number: 2,
        sectionPageNumber: 1,
        headerFooterRefs: {
          footerDefault: "default-footer",
          footerEven: "even-footer",
        },
        fragments: [],
      },
      pageOptions,
      {
        footerContentByRId: new Map([
          ["default-footer", headerFooterTextContent("Default footer")],
          ["even-footer", headerFooterTextContent("Even footer")],
        ]),
      },
    );

    expect(applied).toBe(true);
    expect(pageOptions).toEqual({
      footerContent: headerFooterTextContent("Default footer"),
    });
  });

  test("resolves even footers from the logical page number when enabled", () => {
    const pageOptions = {};
    const applied = applySectionHeaderFooterOptions(
      {
        ...page,
        number: 2,
        logicalNumber: 14,
        sectionPageNumber: 2,
        headerFooterRefs: {
          evenAndOddHeaders: true,
          footerDefault: "default-footer",
          footerEven: "even-footer",
        },
        fragments: [],
      },
      pageOptions,
      {
        footerContentByRId: new Map([
          ["default-footer", headerFooterTextContent("Default footer")],
          ["even-footer", headerFooterTextContent("Even footer")],
        ]),
      },
    );

    expect(applied).toBe(true);
    expect(pageOptions).toEqual({
      footerContent: headerFooterTextContent("Even footer"),
    });
  });

  test("uses first-page furniture by section ordinal even when its logical number is even", () => {
    const pageOptions = {};
    applySectionHeaderFooterOptions(
      {
        ...page,
        logicalNumber: 14,
        sectionPageNumber: 1,
        headerFooterRefs: {
          titlePg: true,
          evenAndOddHeaders: true,
          footerFirst: "first-footer",
          footerEven: "even-footer",
        },
        fragments: [],
      },
      pageOptions,
      {
        footerContentByRId: new Map([
          ["first-footer", headerFooterTextContent("First footer")],
          ["even-footer", headerFooterTextContent("Even footer")],
        ]),
      },
    );

    expect(pageOptions).toEqual({
      footerContent: headerFooterTextContent("First footer"),
    });
  });

  test("leaves enabled even-page slots blank when no even part exists", () => {
    const pageOptions = {
      headerContent: headerFooterTextContent("Odd header"),
      footerContent: headerFooterTextContent("Odd footer"),
    };
    const applied = applySectionHeaderFooterOptions(
      {
        ...page,
        number: 2,
        logicalNumber: 2,
        sectionPageNumber: 2,
        headerFooterRefs: {
          evenAndOddHeaders: true,
          headerDefault: "default-header",
          footerDefault: "default-footer",
        },
        fragments: [],
      },
      pageOptions,
      {
        headerContentByRId: new Map([
          ["default-header", headerFooterTextContent("Odd header")],
        ]),
        footerContentByRId: new Map([
          ["default-footer", headerFooterTextContent("Odd footer")],
        ]),
      },
    );

    expect(applied).toBe(true);
    expect(pageOptions).toEqual({});
  });

  test("keeps top-and-bottom text boxes in header flow", () => {
    const textBoxBlock: TextBoxBlock = {
      kind: "textBox",
      id: "hf-box",
      width: 160,
      height: 40,
      displayMode: "block",
      wrapType: "topAndBottom",
      content: [],
    };
    const afterBlock: ParagraphBlock = {
      kind: "paragraph",
      id: "hf-after",
      runs: [{ kind: "text", text: "After box" }],
    };

    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        headerContent: {
          blocks: [textBoxBlock, afterBlock],
          measures: [
            textBoxMeasure(textBoxBlock.width, textBoxBlock.height),
            {
              kind: "paragraph",
              lines: [],
              totalHeight: 12,
            },
          ],
          height: 52,
        },
      },
    );

    const paragraphs = collectByClass(
      pageElement as unknown as FakeElement,
      "layout-paragraph",
    );
    const afterParagraph = paragraphs.find(
      (element) => element.dataset["blockId"] === "hf-after",
    );

    expect(afterParagraph?.style["top"]).toBe("40px");
  });

  test("honors page-relative vertical positions for footer text boxes", () => {
    const emusPerPixel = 9_525;
    const anchoredTop = 900;
    const textBoxBlock: TextBoxBlock = {
      kind: "textBox",
      id: "positioned-footer-box",
      width: 80,
      height: 20,
      content: [],
      wrapType: "behind",
      position: {
        vertical: {
          relativeTo: "page",
          posOffset: anchoredTop * emusPerPixel,
        },
      },
    };

    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        footerContent: {
          rId: "rIdFooter",
          blocks: [textBoxBlock],
          measures: [textBoxMeasure(textBoxBlock.width, textBoxBlock.height)],
          height: 0,
        },
      },
    ) as unknown as FakeElement;

    const textBox = findByClass(pageElement, "layout-textbox");
    expect(textBox?.parent).toBe(pageElement);
    expect(textBox?.style["top"]).toBe(`${anchoredTop}px`);
    expect(textBox?.dataset["hfSlotKind"]).toBe("footer");
    expect(textBox?.dataset["hfRid"]).toBe("rIdFooter");
  });

  test("positions a paragraph-owned header text box from its host paragraph", () => {
    const emusPerPixel = 9_525;
    const hostBlock: ParagraphBlock = {
      kind: "paragraph",
      id: "text-box-host",
      runs: [{ kind: "text", text: "Host" }],
    };
    const textBoxBlock: TextBoxBlock = {
      kind: "textBox",
      id: "owned-header-box",
      width: 80,
      height: 20,
      content: [],
      wrapType: "inFront",
      position: {
        vertical: {
          relativeTo: "paragraph",
          posOffset: 8 * emusPerPixel,
        },
      },
    };
    Reflect.set(
      textBoxBlock,
      Symbol.for("stll.textBoxAnchorBlockId"),
      hostBlock.id,
    );

    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        headerContent: {
          blocks: [hostBlock, textBoxBlock],
          measures: [
            { kind: "paragraph", lines: [], totalHeight: 12 },
            textBoxMeasure(textBoxBlock.width, textBoxBlock.height),
          ],
          height: 12,
        },
      },
    ) as unknown as FakeElement;

    expect(findByClass(pageElement, "layout-textbox")?.style["top"]).toBe(
      "8px",
    );
  });

  test("keeps line-relative header text boxes anchored to the current flow cursor", () => {
    const emusPerPixel = 9_525;
    const hostBlock: ParagraphBlock = {
      kind: "paragraph",
      id: "line-anchor-host",
      runs: [{ kind: "text", text: "Host" }],
    };
    const textBoxBlock: TextBoxBlock = {
      kind: "textBox",
      id: "line-relative-header-box",
      width: 80,
      height: 20,
      content: [],
      wrapType: "inFront",
      position: {
        vertical: {
          relativeTo: "line",
          posOffset: 8 * emusPerPixel,
        },
      },
    };
    Reflect.set(
      textBoxBlock,
      Symbol.for("stll.textBoxAnchorBlockId"),
      hostBlock.id,
    );

    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        headerContent: {
          blocks: [hostBlock, textBoxBlock],
          measures: [
            { kind: "paragraph", lines: [], totalHeight: 12 },
            textBoxMeasure(textBoxBlock.width, textBoxBlock.height),
          ],
          height: 12,
        },
      },
    ) as unknown as FakeElement;

    expect(findByClass(pageElement, "layout-textbox")?.style["top"]).toBe(
      "20px",
    );
  });

  test("interactive header/footer box tracks the flow band, not a floating shape's extent (#869)", () => {
    const para = (id: string): ParagraphBlock => ({
      kind: "paragraph",
      id,
      runs: [{ kind: "text", text: "x" }],
    });
    const measure = { kind: "paragraph" as const, lines: [], totalHeight: 30 };

    // Header with a page-anchored shape whose visualBottom extends far below the
    // 30px flow band: the interactive box must stay 30px (not 600px), or it
    // would sit over the body and swallow its clicks.
    const headerPage = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        headerContent: {
          blocks: [para("h")],
          measures: [measure],
          height: 30,
          visualTop: 0,
          visualBottom: 600,
        },
      },
    );
    expect(
      findByClass(headerPage as unknown as FakeElement, "layout-page-header")
        ?.style["height"],
    ).toBe("30px");

    // Footer with a shape anchored ABOVE the footer line (very negative
    // visualTop): the box must not grow upward into the body.
    const renderFooter = (visualTop: number, visualBottom: number) =>
      renderPage(
        { ...page, fragments: [] },
        { ...testPageFields(), section: "body" },
        {
          document: fakeDocument,
          footerContent: {
            blocks: [para("f")],
            measures: [measure],
            height: 30,
            visualTop,
            visualBottom,
          },
        },
      );
    const plainFooter = findByClass(
      renderFooter(0, 30) as unknown as FakeElement,
      "layout-page-footer",
    );
    const shapedFooter = findByClass(
      renderFooter(-500, 30) as unknown as FakeElement,
      "layout-page-footer",
    );
    // Height pins to the 30px flow band regardless of the above-flow shape...
    expect(shapedFooter?.style["height"]).toBe("30px");
    // ...and the box top does not move up with the shape (no body coverage).
    expect(shapedFooter?.style["top"]).toBe(plainFooter?.style["top"]);
  });

  test("does not clip header content overflowing the flow band within the margin (#869)", () => {
    // A non-image floating object (e.g. a positioned text box) extends past the
    // 30px flow band but stays within the page margin. After the box shrank to
    // the flow band, clipping it to the box would cut the object off; it must
    // stay visible.
    const headerPage = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        headerContent: {
          blocks: [
            {
              kind: "paragraph",
              id: "h",
              runs: [{ kind: "text", text: "x" }],
            } as ParagraphBlock,
          ],
          measures: [{ kind: "paragraph", lines: [], totalHeight: 30 }],
          height: 30,
          visualTop: 0,
          visualBottom: 45,
        },
      },
    );
    const header = findByClass(
      headerPage as unknown as FakeElement,
      "layout-page-header",
    );
    expect(header?.style["overflow"]).not.toBe("hidden");
  });

  test("preserves footer content offset when moving behind images to the page layer", () => {
    const footerNaturalTop = page.size.h - 48;
    const footerImageBlock: ParagraphBlock = {
      kind: "paragraph",
      id: "footer-background",
      runs: [
        {
          kind: "image",
          src: "footer-bg.png",
          width: 160,
          height: 40,
          wrapType: "behind",
          position: {
            vertical: { relativeTo: "page", posOffset: 0 },
          },
        },
      ],
    };

    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        footerContent: {
          rId: "rIdFooter",
          blocks: [footerImageBlock],
          measures: [{ kind: "paragraph", lines: [], totalHeight: 0 }],
          height: 0,
          visualTop: -footerNaturalTop,
          visualBottom: -footerNaturalTop + 40,
        },
      },
    );

    const image = (pageElement as unknown as FakeElement).querySelector("img");

    expect(image?.parent).toBe(pageElement);
    expect(image?.style["top"]).toBe("0px");
    expect(image?.style["left"]).toBe("72px");
    expect(image?.style["zIndex"]).toBe("0");
    expect(image?.dataset["hfSlotKind"]).toBe("footer");
    expect(image?.dataset["hfRid"]).toBe("rIdFooter");
  });

  test("paints the header and footer, page-anchored pictures included, as one layer under the body", () => {
    const pagePicture = (
      id: string,
      text: string,
      wrapType: "behind" | "inFront",
    ): ParagraphBlock => ({
      kind: "paragraph",
      id,
      runs: [
        { kind: "text", text },
        {
          kind: "image",
          src: `${id}.png`,
          width: 600,
          height: 400,
          wrapType,
          position: {
            horizontal: { relativeTo: "page", posOffset: 0 },
            vertical: { relativeTo: "page", posOffset: 0 },
          },
        },
      ],
    });
    const story = (block: ParagraphBlock, rId: string) => ({
      rId,
      blocks: [block],
      measures: [{ kind: "paragraph" as const, lines: [], totalHeight: 12 }],
      height: 12,
    });

    const pageElement = renderPage(
      { ...page, fragments: [] },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        pageBorders: {
          zOrder: "back",
          top: {
            style: "single",
            size: 8,
            space: 12,
            color: { rgb: "000000" },
          },
        },
        watermark: { kind: "text", text: "DRAFT" },
        headerContent: story(
          pagePicture("header-banner", "Header", "inFront"),
          "rIdHeader",
        ),
        footerContent: story(
          pagePicture("footer-wash", "Footer", "behind"),
          "rIdFooter",
        ),
      },
    ) as unknown as FakeElement;

    const indexOf = (match: (child: FakeElement) => boolean): number =>
      pageElement.children.findIndex(match);
    const ofClass = (className: string) => (child: FakeElement) =>
      child.className.split(" ").includes(className);
    const backBorder = indexOf(ofClass("layout-page-border"));
    const watermark = indexOf(ofClass("layout-page-watermark"));
    const behindPicture = indexOf((child) => child.tagName === "img");
    const header = indexOf(ofClass("layout-page-header"));
    const footer = indexOf(ofClass("layout-page-footer"));
    const body = indexOf(ofClass("layout-page-content"));

    expect(backBorder).toBe(0);
    expect(watermark).toBeGreaterThan(backBorder);
    // The footer's behind-text picture is the bottom of the layer, under the
    // text of both stories but over the watermark.
    expect(behindPicture).toBeGreaterThan(watermark);
    expect(behindPicture).toBeLessThan(header);
    expect(header).toBeLessThan(footer);
    expect(footer).toBeLessThan(body);
    // The header's in-front picture stays in the header slot, so the body
    // covers it wherever the two overlap.
    expect(pageElement.children[header]?.querySelector("img")).not.toBeNull();
    expect(pageElement.children[header]?.style["isolation"]).toBe("isolate");
    expect(pageElement.children[footer]?.style["isolation"]).toBe("isolate");
    expect(
      pageElement.children.map((child) => child.dataset["pageLayer"]),
    ).toEqual([
      "backBorder",
      "watermark",
      "headerFooter",
      "headerFooter",
      "headerFooter",
      "body",
    ]);
  });

  test("uses authored bottom margins for body bottom-margin anchors after footer clearance expands", () => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "body-float",
      runs: [
        {
          kind: "image",
          src: "body-float.png",
          width: 80,
          height: 24,
          displayMode: "float",
          wrapType: "behind",
          position: {
            vertical: { relativeTo: "bottomMargin", align: "top" },
          },
        },
      ],
    };
    const blockLookup: BlockLookup = new Map([
      [
        "body-float",
        { block, measure: { kind: "paragraph", lines: [], totalHeight: 0 } },
      ],
    ]);

    const pageElement = renderPage(
      {
        ...page,
        authoredMargins: { top: 72, right: 72, bottom: 72, left: 72 },
        margins: { top: 120, right: 72, bottom: 160, left: 72 },
        fragments: [
          {
            kind: "paragraph",
            blockId: "body-float",
            x: 72,
            y: 120,
            width: 672,
            height: 0,
            fromLine: 0,
            toLine: 0,
          },
        ],
      },
      { ...testPageFields(), section: "body" },
      {
        document: fakeDocument,
        blockLookup,
      },
    ) as unknown as FakeElement;

    const image = pageElement.querySelector("img");
    const floatContainer = image?.parent;
    expect(floatContainer?.style["top"]).toBe(`${page.size.h - 120 - 72}px`);
    expect(floatContainer?.style["top"]).not.toBe(
      `${page.size.h - 120 - 160}px`,
    );
  });
});

describe("footnote rendering", () => {
  test("renders structured footnote fields with the page render context", () => {
    const footnoteParagraph: ParagraphBlock = {
      kind: "paragraph",
      id: "fn-page-field",
      runs: [
        { kind: "text", text: "Page " },
        { kind: "field", fieldType: "PAGE", fallback: "0" },
        { kind: "text", text: " of " },
        { kind: "field", fieldType: "NUMPAGES", fallback: "0" },
      ],
    };
    const footnoteMeasure: ParagraphMeasure = {
      kind: "paragraph",
      lines: [
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 3,
          toChar: 1,
          width: 72,
          ascent: 8,
          descent: 2,
          lineHeight: 12,
          // Measured as a note measures its page numbers: painted per page.
          fieldText: new Map([
            [1, { type: "perPage", measureText: "0" }],
            [3, { type: "perPage", measureText: "0" }],
          ]),
        },
      ],
      totalHeight: 12,
    };

    const pageEl = renderPage(
      {
        ...page,
        footnoteReservedHeight: 24,
        fragments: [],
      },
      {
        ...testPageFields({
          pageNumber: 7,
          pageNumberFormat: "upperRoman",
          totalPages: 9,
        }),
        section: "body",
      },
      {
        document: fakeDocument,
        footnoteArea: [
          {
            displayNumber: "1",
            content: {
              blocks: [footnoteParagraph],
              measures: [footnoteMeasure],
              height: 12,
            },
          },
        ],
      },
    );

    expect(pageEl.textContent).toContain("Page VII of 9");
  });

  test("renders structured table footnote content without body PM anchors", () => {
    const tableBlock: TableBlock = {
      kind: "table",
      id: "fn-table",
      pmStart: 1,
      pmEnd: 20,
      rows: [
        {
          id: "row-1",
          cells: [
            {
              id: "cell-1",
              blocks: [
                {
                  kind: "paragraph",
                  id: "cell-p-1",
                  pmStart: 2,
                  pmEnd: 8,
                  runs: [{ kind: "text", text: "Cell", pmStart: 3, pmEnd: 7 }],
                },
              ],
              padding: { top: 0, right: 7, bottom: 0, left: 7 },
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const tableMeasure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [
                {
                  kind: "paragraph",
                  lines: [
                    {
                      fromRun: 0,
                      fromChar: 0,
                      toRun: 0,
                      toChar: 4,
                      width: 24,
                      ascent: 8,
                      descent: 2,
                      lineHeight: 12,
                    },
                  ],
                  totalHeight: 12,
                },
              ],
              width: 100,
              height: 12,
            },
          ],
          height: 12,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 12,
    };

    const footnoteArea = renderFootnoteArea(
      [
        {
          displayNumber: "1",
          noteId: 7,
          content: {
            blocks: [tableBlock],
            measures: [tableMeasure],
            height: 12,
          },
        },
      ],
      400,
      fakeDocument,
      { ...testPageFields({ pageNumber: 0, totalPages: 0 }), section: "body" },
    );

    expect(footnoteArea.textContent).toContain("Cell");
    expect(
      (footnoteArea as unknown as FakeElement).children.at(1)?.dataset,
    ).toMatchObject({
      noteId: "7",
      noteKind: "footnote",
    });
    expect(collectPmAnchors(footnoteArea as unknown as FakeElement)).toEqual(
      [],
    );
  });
});

describe("footnote paragraph spacing", () => {
  test("starts the lines below the space and shades it between shaded paragraphs", () => {
    const SPACE = 12;
    const LINE = 10;
    const note = ["First", "Second"].map((text) => ({
      block: {
        kind: "paragraph",
        id: text,
        runs: [{ kind: "text", text }],
        attrs: { shading: "ABCDEF", spacing: { before: SPACE } },
      } satisfies ParagraphBlock,
      measure: {
        kind: "paragraph",
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 0,
            toChar: text.length,
            width: 24,
            ascent: 8,
            descent: 2,
            lineHeight: LINE,
          },
        ],
        totalHeight: SPACE + LINE,
      } satisfies ParagraphMeasure,
    }));
    const area = renderFootnoteArea(
      [
        {
          displayNumber: "1",
          noteId: 7,
          content: {
            blocks: note.map(({ block }) => block),
            measures: note.map(({ measure }) => measure),
            height: 2 * (SPACE + LINE),
          },
        },
      ],
      400,
      fakeDocument,
      { ...testPageFields({ pageNumber: 0, totalPages: 0 }), section: "body" },
    );
    const elements: FakeElement[] = [];
    const collect = (element: FakeElement) => {
      elements.push(element);
      for (const child of element.children) collect(child);
    };
    collect(area as unknown as FakeElement);
    const withClass = (name: string) =>
      elements.filter(({ className }) => className.split(" ").includes(name));

    expect(
      withClass("layout-paragraph").map(({ style }) => style["top"]),
    ).toEqual([`${SPACE}px`, `${2 * SPACE + LINE}px`]);
    expect(
      withClass("layout-paragraph-shading-gap").map(({ style }) => [
        style["top"],
        style["height"],
      ]),
    ).toEqual([[`${-SPACE}px`, `${SPACE}px`]]);
  });
});

describe("flowed endnote painting", () => {
  test("addresses endnote fragments by note and draws the separator rules", () => {
    withFakeTextMeasure(() => {
      const noteBlock: ParagraphBlock = {
        kind: "paragraph",
        id: "endnote-2-0",
        runs: [{ kind: "text", text: "Note" }],
      };
      const noteMeasure: ParagraphMeasure = {
        kind: "paragraph",
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 0,
            toChar: 4,
            width: 24,
            ascent: 8,
            descent: 2,
            lineHeight: 12,
          },
        ],
        totalHeight: 12,
      };
      const rendered = renderPage(
        {
          ...page,
          fragments: [
            {
              kind: "paragraph",
              blockId: "endnote-2-0",
              x: 72,
              y: 100,
              width: 672,
              height: 12,
              fromLine: 0,
              toLine: 1,
            },
          ],
          noteSeparators: [{ x: 72, y: 90, width: 221.76 }],
        },
        { ...testPageFields(), section: "body" },
        {
          document: fakeDocument,
          blockLookup: new Map([
            [
              "endnote-2-0",
              {
                block: noteBlock,
                measure: noteMeasure,
                noteStory: { kind: "endnote", noteId: 2 },
              },
            ],
          ]),
        },
      ) as unknown as FakeElement;

      const paragraph = collectByClass(rendered, "layout-paragraph").at(0);
      expect(paragraph?.dataset).toMatchObject({
        noteKind: "endnote",
        noteId: "2",
      });

      const rule = findByClass(rendered, "layout-note-separator");
      expect(rule?.style["left"]).toBe("0px");
      expect(rule?.style["top"]).toBe("18px");
      expect(rule?.style["width"]).toBe("221.76px");
      expect(rule?.style["height"]).toBe("0.5px");
    });
  });
});
