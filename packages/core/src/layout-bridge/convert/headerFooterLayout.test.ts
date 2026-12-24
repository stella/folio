import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import { resolveStateStory } from "../../__tests__/reference-editor/markupViewProjection";
import {
  EXPECTED_CANCELLED_STYLE_TOGGLES,
  findStyleToggleRun,
  makeStyleToggleDefinitions,
  makeStyleToggleParagraph,
} from "../../__tests__/styleToggleFlowFixture";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks as measureFlow } from "../../layout-engine/measure/measureBlocks";
import {
  readTextBoxAnchorBlockId,
  recordTextBoxAnchorBlockId,
} from "../../layout-engine/measure/textBoxAnchor";
import { DEFAULT_TEXTBOX_MARGINS } from "../../layout-engine/types";
import type {
  FlowBlock,
  HeaderFooterContent,
  Measure,
  ParagraphBlock,
  TableBlock,
  TextBoxBlock,
} from "../../layout-engine/types";
import { proseDocToBlocks } from "../../prosemirror/conversion/fromProseDoc";
import { headerFooterToProseDoc } from "../../prosemirror/conversion/toProseDoc";
import { schema } from "../../prosemirror/schema";
import type { BlockContent, HeaderFooter } from "../../types/document";
import type { HeaderFooterMetrics } from "./headerFooterLayout";
import {
  calculateHeaderFooterBodyTopClearance,
  calculateHeaderFooterMarginPushBounds,
  calculateHeaderFooterVisualBounds,
  convertHeaderFooterPmDocToContent,
  convertHeaderFooterToContent,
  normalizeHeaderFooterMeasureBlocks,
  reserveHeaderFooterFullWidthWrapBands,
} from "./headerFooterLayout";

const DETACHED_WATERMARK_HOST = Symbol.for("stll.detachedWatermarkHost");

const headerFooterToProseDocWithDetachedWatermarkHost = (
  headerFooter: HeaderFooter,
) => {
  const markedContent: BlockContent[] = headerFooter.content.map(
    (block, blockIndex) => {
      if (
        blockIndex !== headerFooter.watermarkBlockIndex ||
        block.type !== "paragraph"
      ) {
        return block;
      }
      return { ...block, [DETACHED_WATERMARK_HOST]: true };
    },
  );
  return headerFooterToProseDoc(markedContent);
};

const metrics: HeaderFooterMetrics = {
  section: "header",
  pageSize: { w: 600, h: 800 },
  margins: {
    top: 100,
    right: 72,
    bottom: 100,
    left: 72,
    header: 48,
    footer: 48,
  },
};

const tableMeasure = (totalHeight: number): Measure => ({
  kind: "table",
  rows: [],
  columnWidths: [],
  totalWidth: 120,
  totalHeight,
});

function paragraph(opts: Partial<ParagraphBlock> = {}): ParagraphBlock {
  return {
    kind: "paragraph",
    id: opts.id ?? "p",
    runs: opts.runs ?? [{ kind: "text", text: "Header" }],
    ...(opts.attrs ? { attrs: opts.attrs } : {}),
  };
}

function emptyParagraph(opts: Partial<ParagraphBlock> = {}): ParagraphBlock {
  return paragraph({ ...opts, runs: [] });
}

function table(blocks: FlowBlock[] = []): TableBlock {
  return {
    kind: "table",
    id: "table",
    rows: [
      {
        id: "row",
        cells: [
          {
            id: "cell",
            blocks,
          },
        ],
      },
    ],
  };
}

function measureBlocks(blocks: FlowBlock[]): Measure[] {
  return blocks.map((block) => {
    if (block.kind === "table") {
      return {
        kind: "table",
        rows: [],
        columnWidths: [120],
        totalWidth: 120,
        totalHeight: 24,
      };
    }
    if (block.kind === "image") {
      return {
        kind: "image",
        width: block.width,
        height: block.height,
      };
    }
    if (block.kind === "textBox") {
      return {
        kind: "textBox",
        width: block.width,
        height: block.height ?? 12,
        cornerRadius: 0,
        contentInsets: DEFAULT_TEXTBOX_MARGINS,
        innerMeasures: [],
      };
    }

    return {
      kind: "paragraph",
      lines: [],
      totalHeight:
        block.kind === "paragraph" && block.attrs?.suppressEmptyParagraphHeight
          ? 0
          : 12,
    };
  });
}

describe("header/footer character-style cascade", () => {
  test.each(["header", "footer"] as const)(
    "resolves every toggle for initial %s content",
    (section) => {
      const styles = makeStyleToggleDefinitions();
      const headerFooter: HeaderFooter = {
        type: section,
        hdrFtrType: "default",
        content: [makeStyleToggleParagraph()],
      };
      const result = convertHeaderFooterToContent(
        headerFooter,
        456,
        { ...metrics, section },
        {
          styles,
          measureBlocks,
        },
      );

      expect(result).toBeDefined();
      expect(findStyleToggleRun(result?.blocks ?? [])).toMatchObject(
        EXPECTED_CANCELLED_STYLE_TOGGLES,
      );
    },
  );

  test.each(["header", "footer"] as const)(
    "resolves every toggle for live %s ProseMirror content",
    (section) => {
      const styles = makeStyleToggleDefinitions();
      const pmDoc = headerFooterToProseDoc([makeStyleToggleParagraph()], {
        styles,
      });
      const result = convertHeaderFooterPmDocToContent(
        pmDoc,
        456,
        { ...metrics, section },
        {
          styles,
          measureBlocks,
        },
      );

      expect(result).toBeDefined();
      expect(findStyleToggleRun(result?.blocks ?? [])).toMatchObject(
        EXPECTED_CANCELLED_STYLE_TOGGLES,
      );
    },
  );
});

describe("reserveHeaderFooterFullWidthWrapBands", () => {
  test.each(["header", "footer"] as const)(
    "advances past a paragraph-relative wrapping image that spans a %s story",
    (section) => {
      const blocks: FlowBlock[] = [
        paragraph({
          runs: [
            {
              kind: "image",
              src: "synthetic.png",
              width: 520,
              height: 40,
              wrapType: "square",
              position: {
                horizontal: { relativeTo: "column", posOffset: -100_000 },
                vertical: { relativeTo: "paragraph", posOffset: 95_250 },
              },
            },
          ],
        }),
      ];

      const measures = reserveHeaderFooterFullWidthWrapBands({
        blocks,
        measures: [{ kind: "paragraph", lines: [], totalHeight: 12 }],
        contentWidth: 456,
        metrics: { ...metrics, section },
      });

      expect(measures[0]).toMatchObject({ kind: "paragraph", totalHeight: 62 });
    },
  );

  test("does not reserve a band when story content can wrap beside the image", () => {
    const blocks: FlowBlock[] = [
      paragraph({
        runs: [
          {
            kind: "image",
            src: "synthetic.png",
            width: 120,
            height: 40,
            wrapType: "square",
            position: {
              horizontal: { relativeTo: "column", posOffset: 0 },
              vertical: { relativeTo: "paragraph", posOffset: 95_250 },
            },
          },
        ],
      }),
    ];
    const original = { kind: "paragraph" as const, lines: [], totalHeight: 12 };

    expect(
      reserveHeaderFooterFullWidthWrapBands({
        blocks,
        measures: [original],
        contentWidth: 456,
        metrics,
      })[0],
    ).toBe(original);
  });
});

describe("calculateHeaderFooterVisualBounds", () => {
  test("accounts for page-anchored floating table bounds", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "table",
        id: "floating-table",
        rows: [],
        floating: {
          vertAnchor: "page",
          tblpYSpec: "bottom",
        },
      },
    ];

    const bounds = calculateHeaderFooterVisualBounds(
      blocks,
      [tableMeasure(50)],
      0,
      metrics,
    );

    expect(bounds).toEqual({ visualTop: 0, visualBottom: 752 });
  });

  test.each(["header", "footer"] as const)(
    "a text-anchored floating table stays with its %s's text",
    (section) => {
      const bounds = calculateHeaderFooterVisualBounds(
        [
          {
            kind: "table",
            id: "floating-table",
            rows: [],
            floating: { vertAnchor: "text", tblpY: 1 },
          },
        ],
        [tableMeasure(30)],
        12,
        { ...metrics, section },
      );

      expect(bounds).toEqual({ visualTop: 0, visualBottom: 31 });
    },
  );

  const introParagraph: ParagraphBlock = {
    kind: "paragraph",
    id: "intro",
    runs: [{ kind: "text", text: "Intro" }],
  };
  const introMeasure: Measure = {
    kind: "paragraph",
    lines: [],
    totalHeight: 12,
  };

  test.each([
    { name: "offset", floating: { tblpY: 5 }, bottom: 12 + 5 + 30 },
    {
      name: "alignment over an offset",
      floating: { tblpY: 5, tblpYSpec: "bottom" },
      bottom: 12 + 30,
    },
  ] as const)(
    "a text-anchored floating table starts where the flow stands: $name",
    ({ floating, bottom }) => {
      const floatingTable: TableBlock = {
        kind: "table",
        id: "floating-table",
        rows: [],
        floating: { vertAnchor: "text", ...floating },
      };
      const measures = [introMeasure, tableMeasure(30)];

      expect(
        calculateHeaderFooterVisualBounds(
          [introParagraph, floatingTable],
          measures,
          12,
          metrics,
        ),
      ).toEqual({ visualTop: 0, visualBottom: bottom });
      expect(
        calculateHeaderFooterMarginPushBounds(
          [introParagraph, floatingTable],
          measures,
          12,
          metrics,
        ),
      ).toEqual({ top: 0, bottom });
    },
  );

  test.each([-70, 0, 40])(
    "a text-anchored floating table at %d reserves no body space from a footer",
    (tblpY) => {
      expect(
        calculateHeaderFooterMarginPushBounds(
          [
            {
              kind: "table",
              id: "floating-table",
              rows: [],
              floating: { vertAnchor: "text", tblpY },
            },
            introParagraph,
          ],
          [tableMeasure(80), introMeasure],
          12,
          { ...metrics, section: "footer" },
        ),
      ).toEqual({ top: 0, bottom: 12 });
    },
  );

  test("measures a text box from the paragraph holding its anchor", () => {
    const box: TextBoxBlock = {
      kind: "textBox",
      id: "box",
      width: 100,
      height: 40,
      displayMode: "float",
      wrapType: "inFront",
      content: [],
      position: {
        vertical: { relativeTo: "paragraph", posOffset: -10 * 9525 },
      },
    };
    recordTextBoxAnchorBlockId(box, "intro");

    expect(
      calculateHeaderFooterVisualBounds(
        [introParagraph, box],
        [
          introMeasure,
          {
            kind: "textBox",
            width: 100,
            height: 40,
            cornerRadius: 0,
            contentInsets: DEFAULT_TEXTBOX_MARGINS,
            innerMeasures: [],
          },
        ],
        12,
        metrics,
      ),
    ).toEqual({ visualTop: -10, visualBottom: 30 });
  });

  test("defaults floating table bounds to the source cursor position", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "intro",
        runs: [{ kind: "text", text: "Intro" }],
      },
      {
        kind: "table",
        id: "floating-table",
        rows: [],
        floating: {},
      },
    ];

    const bounds = calculateHeaderFooterVisualBounds(
      blocks,
      [
        {
          kind: "paragraph",
          lines: [],
          totalHeight: 20,
        },
        tableMeasure(50),
      ],
      20,
      metrics,
    );

    expect(bounds).toEqual({ visualTop: 0, visualBottom: 70 });
  });

  test("does not advance visual flow for floating text boxes before normal content", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "textBox",
        id: "letterhead",
        width: 560,
        height: 1100,
        displayMode: "float",
        content: [],
      },
      {
        kind: "paragraph",
        id: "title",
        runs: [{ kind: "text", text: "Header" }],
      },
    ];

    const bounds = calculateHeaderFooterVisualBounds(
      blocks,
      [
        {
          kind: "textBox",
          width: 560,
          height: 1100,
          cornerRadius: 0,
          contentInsets: DEFAULT_TEXTBOX_MARGINS,
          innerMeasures: [],
        },
        { kind: "paragraph", lines: [], totalHeight: 12 },
      ],
      12,
      metrics,
    );

    expect(bounds).toEqual({ visualTop: 0, visualBottom: 1100 });
  });

  test("uses page-anchored vertical position for floating text box visual bounds", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "textBox",
        id: "letterhead-box",
        width: 560,
        height: 200,
        displayMode: "float",
        position: {
          vertical: { relativeTo: "margin", posOffset: -1_460_500 },
        },
        content: [],
      },
      {
        kind: "paragraph",
        id: "title",
        runs: [{ kind: "text", text: "Header" }],
      },
    ];

    const bounds = calculateHeaderFooterVisualBounds(
      blocks,
      [
        {
          kind: "textBox",
          width: 560,
          height: 200,
          cornerRadius: 0,
          contentInsets: DEFAULT_TEXTBOX_MARGINS,
          innerMeasures: [],
        },
        { kind: "paragraph", lines: [], totalHeight: 12 },
      ],
      12,
      metrics,
    );

    expect(bounds).toEqual({ visualTop: -101, visualBottom: 99 });
  });

  test("includes behindDoc images in visualBottom (render+hash signal)", () => {
    // Full-page letterhead: anchored to "margin", posOffset -1460500 EMU
    // (≈ -153px) places the image just above the body margin and its 1117px
    // height covers the whole page. `visualBottom` keeps tracking the
    // image so the renderer's option hash invalidates when the letterhead
    // changes.
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "letterhead",
        runs: [
          {
            kind: "image",
            src: "letterhead.png",
            width: 790,
            height: 1117,
            wrapType: "behind",
            position: {
              horizontal: { relativeTo: "margin", posOffset: -702_422 },
              vertical: { relativeTo: "margin", posOffset: -1_460_500 },
            },
          },
        ],
      },
    ];

    const bounds = calculateHeaderFooterVisualBounds(
      blocks,
      [{ kind: "paragraph", lines: [], totalHeight: 0 }],
      0,
      metrics,
    );

    // marginTop 100 + emuToPixels(-1_460_500) -153 - flowTop 48 = -101;
    // image bottom = top + 1117 = 1016.
    expect(bounds).toEqual({ visualTop: -101, visualBottom: 1016 });
  });

  test("ignores floating images positioned entirely below the page", () => {
    const footerMetrics: HeaderFooterMetrics = {
      ...metrics,
      section: "footer",
    };
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "footer",
        runs: [
          {
            kind: "image",
            src: "off-page.png",
            width: 100,
            height: 80,
            position: {
              vertical: { relativeTo: "page", posOffset: 8_000_000 },
            },
          },
        ],
      },
    ];

    const bounds = calculateHeaderFooterVisualBounds(
      blocks,
      [{ kind: "paragraph", lines: [], totalHeight: 12 }],
      12,
      footerMetrics,
    );

    expect(bounds).toEqual({ visualTop: 0, visualBottom: 12 });
  });

  test("ignores floating images whose top touches the page bottom edge", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "edge",
        runs: [
          {
            kind: "image",
            src: "edge.png",
            width: 100,
            height: 80,
            position: {
              vertical: { relativeTo: "page", posOffset: 7_620_000 },
            },
          },
        ],
      },
    ];

    const bounds = calculateHeaderFooterVisualBounds(
      blocks,
      [{ kind: "paragraph", lines: [], totalHeight: 12 }],
      12,
      metrics,
    );

    expect(bounds).toEqual({ visualTop: 0, visualBottom: 12 });
  });
});

describe("calculateHeaderFooterMarginPushBounds", () => {
  test("excludes behindDoc image runs so the body margin doesn't reserve a full-page letterhead", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "letterhead",
        runs: [
          {
            kind: "image",
            src: "letterhead.png",
            width: 790,
            height: 1117,
            wrapType: "behind",
            position: {
              horizontal: { relativeTo: "margin", posOffset: -702_422 },
              vertical: { relativeTo: "margin", posOffset: -1_460_500 },
            },
          },
        ],
      },
    ];

    const bounds = calculateHeaderFooterMarginPushBounds(
      blocks,
      [{ kind: "paragraph", lines: [], totalHeight: 0 }],
      0,
      metrics,
    );

    expect(bounds).toEqual({ top: 0, bottom: 0 });
  });

  test("excludes behindDoc image blocks anchored at block level", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "image",
        id: "block-letterhead",
        src: "letterhead.png",
        width: 790,
        height: 1117,
        anchor: { isAnchored: true, behindDoc: true },
      },
    ];

    const bounds = calculateHeaderFooterMarginPushBounds(
      blocks,
      [{ kind: "image", width: 790, height: 1117 }],
      0,
      metrics,
    );

    expect(bounds).toEqual({ top: 0, bottom: 0 });
  });

  test("still counts flowing content (paragraph + in-flow image block)", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "title",
        runs: [{ kind: "text", text: "Header title" }],
      },
      {
        kind: "image",
        id: "inline-logo",
        src: "logo.png",
        width: 120,
        height: 40,
      },
    ];

    const bounds = calculateHeaderFooterMarginPushBounds(
      blocks,
      [
        { kind: "paragraph", lines: [], totalHeight: 12 },
        { kind: "image", width: 120, height: 40 },
      ],
      52,
      metrics,
    );

    expect(bounds).toEqual({ top: 0, bottom: 52 });
  });

  test("excludes a floating text-box letterhead from the body push but keeps it in the visual bounds (eigenpal #709)", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "title",
        runs: [{ kind: "text", text: "Header" }],
      },
      {
        kind: "textBox",
        id: "letterhead",
        width: 560,
        height: 1100,
        displayMode: "float",
        content: [],
      },
    ];
    const measures: Measure[] = [
      { kind: "paragraph", lines: [], totalHeight: 12 },
      {
        kind: "textBox",
        width: 560,
        height: 1100,
        cornerRadius: 0,
        contentInsets: DEFAULT_TEXTBOX_MARGINS,
        innerMeasures: [],
      },
    ];

    // Simulate the pre-fix conversion path, where flowHeight was seeded with
    // paragraph + floating box height. Push still derives from in-flow blocks.
    expect(
      calculateHeaderFooterMarginPushBounds(blocks, measures, 1112, metrics),
    ).toEqual({
      top: 0,
      bottom: 12,
    });
    // Visual: the letterhead is still part of the rendered extent.
    expect(
      calculateHeaderFooterVisualBounds(blocks, measures, 12, metrics)
        .visualBottom,
    ).toBeGreaterThanOrEqual(1100);
  });

  test("excludes a non-behindDoc anchored image block from the body push (eigenpal #709)", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "image",
        id: "anchored-logo",
        src: "logo.png",
        width: 560,
        height: 900,
        anchor: { isAnchored: true },
      },
    ];

    const bounds = calculateHeaderFooterMarginPushBounds(
      blocks,
      [{ kind: "image", width: 560, height: 900 }],
      900,
      metrics,
    );

    expect(bounds).toEqual({ top: 0, bottom: 0 });
  });

  test("excludes anchored (non-behindDoc) image runs from the body push (eigenpal #709)", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "p",
        runs: [
          { kind: "text", text: "x" },
          {
            kind: "image",
            src: "logo.png",
            width: 560,
            height: 900,
            position: {
              horizontal: { relativeTo: "page", posOffset: 0 },
              vertical: { relativeTo: "page", posOffset: 0 },
            },
          },
        ],
      },
    ];

    // Simulate an inflated flowHeight from a paragraph measure plus anchored
    // image extent; only the paragraph's text height pushes.
    const bounds = calculateHeaderFooterMarginPushBounds(
      blocks,
      [{ kind: "paragraph", lines: [], totalHeight: 12 }],
      912,
      metrics,
    );

    expect(bounds).toEqual({ top: 0, bottom: 12 });
  });
});

describe("calculateHeaderFooterBodyTopClearance", () => {
  test("reserves a page-top wrapTopAndBottom anchor even when it paints behind text", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "header-anchor",
        runs: [
          {
            kind: "image",
            src: "logo.png",
            width: 220,
            height: 160,
            wrapType: "topAndBottom",
            position: {
              horizontal: { relativeTo: "page", align: "left" },
              vertical: { relativeTo: "page", align: "top" },
            },
          },
        ],
      },
    ];

    expect(calculateHeaderFooterBodyTopClearance(blocks, 0, metrics)).toBe(160);
  });

  test("does not turn ordinary behindDoc artwork into body clearance", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "letterhead",
        runs: [
          {
            kind: "image",
            src: "letterhead.png",
            width: 600,
            height: 800,
            wrapType: "behind",
            position: {
              horizontal: { relativeTo: "page", align: "left" },
              vertical: { relativeTo: "page", align: "top" },
            },
          },
        ],
      },
    ];

    expect(
      calculateHeaderFooterBodyTopClearance(blocks, 0, metrics),
    ).toBeUndefined();
  });

  test("does not flatten a mid-page wrap band into the top margin", () => {
    const blocks: FlowBlock[] = [
      {
        kind: "paragraph",
        id: "mid-page-anchor",
        runs: [
          {
            kind: "image",
            src: "banner.png",
            width: 300,
            height: 100,
            wrapType: "topAndBottom",
            position: {
              horizontal: { relativeTo: "page", align: "left" },
              vertical: { relativeTo: "page", posOffset: 2_857_500 },
            },
          },
        ],
      },
    ];

    expect(
      calculateHeaderFooterBodyTopClearance(blocks, 0, metrics),
    ).toBeUndefined();
  });
});

describe("header/footer layout conversion", () => {
  test("applies document line-breaking policy to header paragraphs", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Header hyphenation")]),
    ]);

    const result = convertHeaderFooterPmDocToContent(pmDoc, 600, metrics, {
      measureBlocks,
      automaticHyphenation: { enabled: true, consecutiveLineLimit: 2 },
      lineBreakRules: {
        noLineBreaksBefore: { language: "ja-JP", characters: "※" },
      },
    });

    expect(result?.blocks.at(0)).toMatchObject({
      kind: "paragraph",
      attrs: {
        automaticHyphenation: { enabled: true, consecutiveLineLimit: 2 },
        lineBreakRules: {
          noLineBreaksBefore: { language: "ja-JP", characters: "※" },
        },
      },
    });
  });

  test.each(["header", "footer"] as const)(
    "floating drawings keep one authored host line in a %s",
    (section) => {
      withFakeTextMeasure(() => {
        const host = {
          _originalFormatting: { runProperties: { fontSize: 36 } },
        };
        const floating = {
          width: 42,
          height: 60,
          displayMode: "float",
          wrapType: "inFront",
          position: { vertical: { relativeTo: "paragraph", posOffset: 0 } },
        };
        const empty = schema.node("paragraph", host);
        const image = schema.node("image", {
          ...floating,
          src: "data:image/png;base64,",
        });
        const box = (index: number) =>
          schema.node(
            "textBox",
            {
              ...floating,
              _docxPlacement: "standalone",
              _docxGroupId: "group",
              _docxAnchorId: `group:${index}`,
              ...(index === 0 ? { _docxHostParagraph: host } : {}),
            },
            [schema.node("paragraph")],
          );
        const layout = (nodes: (typeof empty)[]) =>
          convertHeaderFooterPmDocToContent(
            schema.node("doc", null, nodes),
            456,
            { ...metrics, section },
            { measureBlocks: measureFlow },
          ) ?? panic("Missing story layout");
        const reference = layout([empty]);
        expect(reference.height).toBeGreaterThan(0);
        const boxes = layout([box(0), box(1)]);
        for (const story of [
          layout([schema.node("paragraph", host, [image])]),
          boxes,
        ]) {
          expect(story.height).toBe(reference.height);
          expect(story.blocks.at(0)).toMatchObject({
            kind: "paragraph",
            attrs: { paragraphMarkFont: { fontSize: 18 } },
          });
        }
        expect(boxes.blocks).toHaveLength(3);
        const line = boxes.blocks.at(0);
        expect(line).not.toHaveProperty("pmStart");
        for (const block of boxes.blocks.slice(1)) {
          expect(block.kind).toBe("textBox");
          expect(readTextBoxAnchorBlockId(block)).toBe(line?.id);
        }
      });
    },
  );

  test("derives flow height before margin push so floating text boxes do not seed the body push", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Header")]),
      schema.node(
        "textBox",
        {
          width: 560,
          height: 1100,
          displayMode: "float",
          wrapType: "behind",
        },
        [schema.node("paragraph", null, [])],
      ),
    ]);

    const result = convertHeaderFooterPmDocToContent(pmDoc, 600, metrics, {
      measureBlocks,
    });

    expect(result?.height).toBe(12);
    expect(result?.marginPushBottom).toBe(12);
    expect(result?.visualBottom).toBe(1112);
  });

  test("keeps topAndBottom text boxes in header/footer flow", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "textBox",
        {
          width: 560,
          height: 300,
          displayMode: "block",
          wrapType: "topAndBottom",
        },
        [schema.node("paragraph", null, [])],
      ),
      schema.node("paragraph", null, [schema.text("Header")]),
    ]);

    const result = convertHeaderFooterPmDocToContent(pmDoc, 600, metrics, {
      measureBlocks,
    });

    // Within half the 800px sheet, so the whole story stays.
    expect(result?.height).toBe(312);
    expect(result?.marginPushBottom).toBe(312);
    expect(result?.visualBottom).toBe(312);
  });

  test("keeps top-and-bottom block text boxes in header/footer flow", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "textBox",
        {
          width: 560,
          height: 40,
          displayMode: "block",
          wrapType: "topAndBottom",
        },
        [schema.node("paragraph", null, [])],
      ),
      schema.node("paragraph", null, [schema.text("After")]),
    ]);

    const result = convertHeaderFooterPmDocToContent(pmDoc, 600, metrics, {
      measureBlocks,
    });

    expect(result?.height).toBe(52);
    expect(result?.marginPushBottom).toBe(52);
    expect(result?.visualBottom).toBe(52);
  });

  test("routes header/footer tables through the body FlowBlock pipeline", () => {
    const header: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "table",
          rows: [
            {
              type: "tableRow",
              cells: [
                {
                  type: "tableCell",
                  content: [{ type: "paragraph", content: [] }],
                },
              ],
            },
          ],
        },
      ],
    };

    const result = convertHeaderFooterToContent(header, 600, metrics, {
      measureBlocks,
    });

    expect(result?.blocks[0]?.kind).toBe("table");
    expect(result?.height).toBe(24);
  });

  test("threads the imported-document terminal font size into header text", () => {
    const header: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "paragraph",
          content: [
            {
              type: "run",
              content: [{ type: "text", text: "Unspecified size" }],
            },
          ],
        },
      ],
    };

    const result = convertHeaderFooterToContent(header, 600, metrics, {
      defaultSize: 10,
      measureBlocks,
    });
    const block = result?.blocks.at(0);

    expect(block?.kind).toBe("paragraph");
    if (block?.kind !== "paragraph") {
      return;
    }
    expect(block.runs.at(0)).toMatchObject({ kind: "text", fontSize: 10 });
  });

  test("complex-script formatting invalidates same-height header/footer content", () => {
    const header = (fontSizeCs: number): HeaderFooter => ({
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "paragraph",
          content: [
            {
              type: "run",
              formatting: {
                fontFamily: { ascii: "Arial", cs: "Traditional Arabic" },
                fontSize: 20,
                fontSizeCs,
                bold: true,
                boldCs: false,
              },
              content: [{ type: "text", text: "Aع" }],
            },
          ],
        },
      ],
    });

    const smaller = convertHeaderFooterToContent(header(20), 600, metrics, {
      measureBlocks,
    });
    const larger = convertHeaderFooterToContent(header(32), 600, metrics, {
      measureBlocks,
    });

    expect(smaller?.height).toBe(larger?.height);
    expect(smaller?.textSig).not.toBe(larger?.textSig);
  });

  test("a rebreak at the same height invalidates header/footer content", () => {
    const header: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "paragraph",
          content: [
            {
              type: "run",
              content: [{ type: "text", text: "Quarterly summary" }],
            },
          ],
        },
      ],
    };
    const brokenAfter =
      (toChar: number) =>
      (blocks: FlowBlock[]): Measure[] =>
        blocks.map(() => ({
          kind: "paragraph",
          lines: [0, toChar].map((fromChar, index) => ({
            fromRun: 0,
            fromChar,
            toRun: 0,
            toChar: index === 0 ? toChar : 17,
            width: 40,
            ascent: 8,
            descent: 2,
            lineHeight: 6,
          })),
          totalHeight: 12,
        }));

    const early = convertHeaderFooterToContent(header, 600, metrics, {
      measureBlocks: brokenAfter(10),
    });
    const late = convertHeaderFooterToContent(header, 600, metrics, {
      measureBlocks: brokenAfter(11),
    });

    expect(early?.height).toBe(late?.height);
    expect(early?.textSig).not.toBe(late?.textSig);
  });

  test("alternate fonts invalidate same-height header/footer content", () => {
    const header: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "paragraph",
          content: [
            {
              type: "run",
              formatting: { fontFamily: { ascii: "Brand Face" } },
              content: [{ type: "text", text: "Header" }],
            },
          ],
        },
      ],
    };

    const calibri = convertHeaderFooterToContent(header, 600, metrics, {
      fontAlternates: new Map([["brand face", "Calibri"]]),
      measureBlocks,
    });
    const cambria = convertHeaderFooterToContent(header, 600, metrics, {
      fontAlternates: new Map([["brand face", "Cambria"]]),
      measureBlocks,
    });

    expect(calibri?.height).toBe(cambria?.height);
    expect(calibri?.textSig).not.toBe(cambria?.textSig);
  });

  test("measures an autofit table wider than the frame at its authored grid", () => {
    // 7200 + 1800 + 1800 twips = 720px against a 600px frame, `w:tblW` auto.
    const cell = (width: number) => ({
      type: "tableCell" as const,
      formatting: { width: { value: width, type: "dxa" as const } },
      content: [{ type: "paragraph" as const, content: [] }],
    });
    const header: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "table",
          columnWidths: [7200, 1800, 1800],
          formatting: { width: { value: 0, type: "auto" } },
          rows: [
            { type: "tableRow", cells: [cell(7200), cell(1800), cell(1800)] },
          ],
        },
      ],
    };
    const measuredTables: TableBlock[] = [];

    convertHeaderFooterToContent(header, 600, metrics, {
      measureBlocks: (blocks) => {
        for (const block of blocks) {
          if (block.kind === "table") {
            measuredTables.push(block);
          }
        }
        return measureBlocks(blocks);
      },
    });

    expect(measuredTables).toHaveLength(1);
    expect(measuredTables[0]?.columnWidths).toEqual([480, 120, 120]);
  });

  test("normalizes inherited spacing inside table-cell paragraphs", () => {
    const [normalized] = normalizeHeaderFooterMeasureBlocks([
      table([
        paragraph({
          id: "nested",
          attrs: {
            spacing: { before: 10, after: 8 },
            spacingExplicit: { before: true },
          },
        }),
      ]),
    ]) as [TableBlock];
    const nested = normalized.rows[0]?.cells[0]?.blocks[0] as ParagraphBlock;

    expect(nested.attrs?.spacing?.before).toBe(10);
    expect(nested.attrs?.spacing?.after).toBeUndefined();
  });

  test.each([
    {
      source: "paragraph formatting",
      attrs: { hasDirectParagraphFormatting: true },
    },
    {
      source: "paragraph-mark formatting",
      attrs: { hasDirectParagraphMarkFormatting: true },
    },
    { source: "an explicit style", attrs: { styleId: "Spacer" } },
  ])(
    "keeps inherited spacing on an empty paragraph authored through $source",
    ({ attrs }) => {
      const [normalized] = normalizeHeaderFooterMeasureBlocks([
        emptyParagraph({ attrs: { spacing: { after: 10 }, ...attrs } }),
      ]);

      expect(normalized).toMatchObject({
        kind: "paragraph",
        attrs: { spacing: { after: 10 } },
      });
    },
  );

  test("strips inherited spacing from a bare empty page-furniture paragraph", () => {
    const [normalized] = normalizeHeaderFooterMeasureBlocks([
      emptyParagraph({ attrs: { spacing: { after: 10 } } }),
    ]);

    expect(normalized).toMatchObject({
      kind: "paragraph",
      attrs: { spacing: {} },
    });
  });

  test("suppresses only the canonical trailing empty paragraph after a final table", () => {
    const blocks = normalizeHeaderFooterMeasureBlocks([
      table(),
      emptyParagraph({ id: "middle" }),
      paragraph({ id: "body" }),
      table(),
      emptyParagraph({ id: "trailing" }),
    ]);

    expect(
      (blocks[1] as ParagraphBlock).attrs?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
    expect(
      (blocks[4] as ParagraphBlock).attrs?.suppressEmptyParagraphHeight,
    ).toBe(true);
  });

  test("keeps top-level footer trailing empty paragraph height for bottom anchoring", () => {
    const blocks = normalizeHeaderFooterMeasureBlocks(
      [table(), emptyParagraph({ id: "trailing-footer" })],
      "footer",
    );

    expect(
      (blocks[1] as ParagraphBlock).attrs?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
  });

  test("excludes canonical trailing empty paragraph from header/footer margin push", () => {
    const blocks = [table(), emptyParagraph({ id: "trailing-footer" })];
    const bounds = calculateHeaderFooterMarginPushBounds(
      blocks,
      [tableMeasure(24), { kind: "paragraph", lines: [], totalHeight: 12 }],
      36,
      { ...metrics, section: "footer" },
    );

    expect(bounds).toEqual({ top: 0, bottom: 24 });
  });

  test("treats an empty text run as canonical trailing empty paragraph for margin push", () => {
    const blocks = [
      table(),
      paragraph({ id: "trailing-footer", runs: [{ kind: "text", text: "" }] }),
    ];
    const bounds = calculateHeaderFooterMarginPushBounds(
      blocks,
      [tableMeasure(24), { kind: "paragraph", lines: [], totalHeight: 12 }],
      36,
      { ...metrics, section: "footer" },
    );

    expect(bounds).toEqual({ top: 0, bottom: 24 });
  });

  for (const section of ["header", "footer"] as const) {
    test.each([
      { heights: [], bottom: 0 },
      { heights: [12], bottom: 0 },
      { heights: [12, 16], bottom: 28 },
      { heights: [10, 12, 14], bottom: 36 },
    ])(
      `reserves authored blank lines in a ${section} with heights $heights`,
      ({ heights, bottom }) => {
        const bounds = calculateHeaderFooterMarginPushBounds(
          heights.map((_, index) => emptyParagraph({ id: String(index) })),
          heights.map((totalHeight) => ({
            kind: "paragraph",
            lines: [],
            totalHeight,
          })),
          heights.reduce((sum, height) => sum + height, 0),
          { ...metrics, section },
        );

        expect(bounds).toEqual({ top: 0, bottom });
      },
    );
  }

  test("keeps a styled watermark host line in body margin clearance", () => {
    const bounds = calculateHeaderFooterMarginPushBounds(
      [emptyParagraph({ id: "watermark-host", attrs: { styleId: "Header" } })],
      [{ kind: "paragraph", lines: [], totalHeight: 12 }],
      12,
      metrics,
    );

    expect(bounds).toEqual({ top: 0, bottom: 12 });
  });

  test("keeps a tab-only story out of body margin clearance", () => {
    const bounds = calculateHeaderFooterMarginPushBounds(
      [paragraph({ id: "tab-only-story", runs: [{ kind: "tab" }] })],
      [{ kind: "paragraph", lines: [], totalHeight: 12 }],
      12,
      metrics,
    );

    expect(bounds).toEqual({ top: 0, bottom: 0 });
  });

  test("keeps authored spacing in empty-story body margin clearance", () => {
    const bounds = calculateHeaderFooterMarginPushBounds(
      [
        emptyParagraph({
          id: "authored-empty-story",
          attrs: { spacingExplicit: { before: true } },
        }),
      ],
      [{ kind: "paragraph", lines: [], totalHeight: 12 }],
      12,
      metrics,
    );

    expect(bounds).toEqual({ top: 0, bottom: 12 });
  });
});

describe("convertHeaderFooterPmDocToContent", () => {
  // PM-doc source path used by the persistent hidden HF EditorView. Every
  // keystroke in the HF PM repaints via this function; the round-trip below
  // proves that "rebuild HeaderFooterContent from PM doc" produces the same
  // visible layout as "rebuild HeaderFooterContent from HeaderFooter.content",
  // so the switch from inline-overlay edit to PM-driven repaint is invisible.
  const pmMetrics: HeaderFooterMetrics = {
    section: "header",
    pageSize: { w: 600, h: 800 },
    margins: {
      top: 100,
      right: 72,
      bottom: 100,
      left: 72,
      header: 48,
      footer: 48,
    },
  };

  test("returns undefined for a null pm doc", () => {
    expect(
      convertHeaderFooterPmDocToContent(null, 456, pmMetrics, {
        measureBlocks,
      }),
    ).toBeUndefined();
  });

  test("matches convertHeaderFooterToContent for paragraph + table fixture", () => {
    const hf: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "Header line" }] },
          ],
        },
        {
          type: "table",
          rows: [
            {
              type: "tableRow",
              cells: [
                {
                  type: "tableCell",
                  content: [
                    {
                      type: "paragraph",
                      content: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "cell" }],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
        { type: "paragraph", content: [] },
      ],
    };

    const fromContent = convertHeaderFooterToContent(hf, 456, pmMetrics, {
      measureBlocks,
    });
    const pmDoc = headerFooterToProseDoc(hf.content);
    const fromPmDoc = convertHeaderFooterPmDocToContent(pmDoc, 456, pmMetrics, {
      measureBlocks,
    });

    expect(fromPmDoc).toBeDefined();
    expect(fromContent).toBeDefined();
    expect(fromPmDoc?.height).toBe(fromContent!.height);
    expect(fromPmDoc?.visualTop).toBe(fromContent!.visualTop);
    expect(fromPmDoc?.visualBottom).toBe(fromContent!.visualBottom);
    expect(fromPmDoc?.blocks.length).toBe(fromContent!.blocks.length);
    expect(fromPmDoc?.measures.length).toBe(fromContent!.measures.length);
    expect(fromPmDoc?.blocks.map((b) => b.kind)).toEqual(
      fromContent!.blocks.map((b) => b.kind),
    );
  });

  test("applies PR #457 trailing-empty-after-table normalization on the PM-doc path", () => {
    const hf: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "table",
          rows: [
            {
              type: "tableRow",
              cells: [
                {
                  type: "tableCell",
                  content: [
                    {
                      type: "paragraph",
                      content: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "in-cell" }],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
        { type: "paragraph", content: [] },
      ],
    };
    const pmDoc = headerFooterToProseDoc(hf.content);
    const out = convertHeaderFooterPmDocToContent(pmDoc, 456, pmMetrics, {
      measureBlocks,
    });
    expect(out).toBeDefined();
    const trailing = out!.measures.at(-1);
    expect(trailing?.kind).toBe("paragraph");
    if (trailing?.kind === "paragraph") {
      expect(trailing.totalHeight).toBe(0);
    }
  });

  test("preserves styled empty header clearance on direct and PM-doc paths", () => {
    const hf: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "paragraph",
          content: [],
          formatting: { styleId: "Header" },
        },
      ],
    };

    const fromContent = convertHeaderFooterToContent(hf, 456, pmMetrics, {
      measureBlocks,
    });
    const pmDoc = headerFooterToProseDoc(hf.content);
    const fromPmDoc = convertHeaderFooterPmDocToContent(pmDoc, 456, pmMetrics, {
      measureBlocks,
    });

    expect(fromContent?.marginPushBottom).toBe(12);
    expect(fromPmDoc?.marginPushBottom).toBe(12);
  });

  test("keeps one line of clearance for an unformatted detached watermark host", () => {
    const hf: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [{ type: "paragraph", content: [] }],
      watermark: { kind: "text", text: "DRAFT" },
      watermarkBlockIndex: 0,
    };

    const fromContent = convertHeaderFooterToContent(hf, 456, pmMetrics, {
      measureBlocks,
    });
    const pmDoc = headerFooterToProseDocWithDetachedWatermarkHost(hf);
    const fromPmDoc = convertHeaderFooterPmDocToContent(pmDoc, 456, pmMetrics, {
      measureBlocks,
    });
    const barePmDoc = headerFooterToProseDoc(hf.content);
    const bare = convertHeaderFooterPmDocToContent(barePmDoc, 456, pmMetrics, {
      measureBlocks,
    });

    expect(fromContent?.blocks.at(0)).toMatchObject({
      kind: "paragraph",
      attrs: { suppressEmptyParagraphHeight: false },
    });
    expect(fromContent?.marginPushBottom).toBe(12);
    expect(fromPmDoc?.marginPushBottom).toBe(12);
    expect(bare?.marginPushBottom).toBe(0);
    expect(fromPmDoc?.textSig).not.toBe(bare?.textSig);
  });

  test.each(["structural", "styled", "watermark"])(
    "measures the %s paragraph after a header table on both input paths",
    (kind) => {
      withFakeTextMeasure(() => {
        const hf: HeaderFooter = {
          type: "header",
          hdrFtrType: "default",
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
              ],
            },
            {
              type: "paragraph",
              content: [],
              ...(kind === "styled"
                ? { formatting: { styleId: "Header" } }
                : {}),
            },
          ],
          ...(kind === "watermark"
            ? {
                watermark: { kind: "text" as const, text: "DRAFT" },
                watermarkBlockIndex: 1,
              }
            : {}),
        };
        const pmDoc = headerFooterToProseDocWithDetachedWatermarkHost(hf);
        const options = { measureBlocks: measureFlow };
        for (const result of [
          convertHeaderFooterToContent(hf, 456, pmMetrics, options),
          convertHeaderFooterPmDocToContent(pmDoc, 456, pmMetrics, options),
        ]) {
          const measuredTable = result?.measures.at(0);
          const mark = result?.measures.at(1);
          if (measuredTable?.kind !== "table" || mark?.kind !== "paragraph") {
            return panic("Expected a table and its final paragraph");
          }
          if (kind === "structural") expect(mark.totalHeight).toBe(0);
          else expect(mark.totalHeight).toBeGreaterThan(0);
          expect(result?.marginPushBottom).toBeCloseTo(
            measuredTable.totalHeight + mark.totalHeight,
          );
          if (kind === "watermark") {
            expect(result?.blocks.at(1)).toMatchObject({
              attrs: { suppressEmptyParagraphHeight: false },
            });
          }
        }
      });
    },
  );

  test("marks the indexed watermark host when another paragraph precedes it", () => {
    const pmDoc = headerFooterToProseDocWithDetachedWatermarkHost({
      type: "header",
      hdrFtrType: "default",
      content: [
        { type: "paragraph", content: [] },
        { type: "paragraph", content: [] },
      ],
      watermarkBlockIndex: 1,
    });

    expect(pmDoc.child(0).attrs["_detachedWatermarkHost"]).toBeNull();
    expect(pmDoc.child(1).attrs["_detachedWatermarkHost"]).toBe(true);
  });

  test("retains a detached watermark host that only contains a text box", () => {
    const pmDoc = headerFooterToProseDocWithDetachedWatermarkHost({
      type: "header",
      hdrFtrType: "default",
      content: [
        {
          type: "paragraph",
          content: [
            {
              type: "run",
              content: [
                {
                  type: "shape",
                  shape: {
                    type: "shape",
                    shapeType: "textBox",
                    size: { width: 914_400, height: 457_200 },
                    textBody: {
                      content: [{ type: "paragraph", content: [] }],
                    },
                  },
                },
              ],
            },
          ],
        },
      ],
      watermarkBlockIndex: 0,
    });

    expect(pmDoc.childCount).toBe(2);
    expect(pmDoc.child(0).type.name).toBe("paragraph");
    expect(pmDoc.child(0).attrs["_detachedWatermarkHost"]).toBe(true);
    expect(pmDoc.child(1).type.name).toBe("textBox");
  });

  test("rejects malformed detached watermark host metadata with its attr path", () => {
    const malformedParagraph = schema.node("paragraph", {
      _detachedWatermarkHost: "invalid",
    });
    const malformedDoc = schema.node("doc", null, [malformedParagraph]);

    expect(() =>
      convertHeaderFooterPmDocToContent(malformedDoc, 456, pmMetrics, {
        measureBlocks,
      }),
    ).toThrow("paragraph.attrs._detachedWatermarkHost");
  });
});

// `0` is the first comment id a package or an editing session numbers.
for (const commentId of [0, 7]) {
  test(`header/footer comment ${String(commentId)} visibility is view-only for live PM stories`, () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("review", [schema.marks["comment"]!.create({ commentId })]),
      ]),
    ]);
    const authored = pmDoc.toJSON();
    for (const showCommentHighlights of [true, false, true]) {
      const content = convertHeaderFooterPmDocToContent(pmDoc, 400, metrics, {
        measureBlocks: (blocks) =>
          blocks.map(() => ({ kind: "paragraph", lines: [], totalHeight: 12 })),
        showCommentHighlights,
      });
      const block = content?.blocks.at(0);
      expect(block?.kind).toBe("paragraph");
      if (block?.kind !== "paragraph") {
        panic("Expected a paragraph block");
      }
      expect(block.runs.find((run) => run.kind === "text")).toMatchObject({
        text: "review",
      });
      const run = block.runs.find((candidate) => candidate.kind === "text");
      expect(run?.kind === "text" ? run.commentIds : undefined).toEqual(
        showCommentHighlights ? [commentId] : undefined,
      );
      expect(pmDoc.toJSON()).toEqual(authored);
    }
  });
}

test("header/footer review projections match resolved stories and preserve authored sources", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.text("before "),
      schema.text("inserted ", [
        schema.marks["insertion"]!.create({ revisionId: 1 }),
      ]),
      schema.text("deleted ", [
        schema.marks["deletion"]!.create({ revisionId: 2 }),
      ]),
      schema.text("after"),
    ]),
  ]);
  const state = EditorState.create({ doc });
  const headerFooter: HeaderFooter = {
    type: "header",
    hdrFtrType: "default",
    content: proseDocToBlocks(doc, []),
  };
  const authoredDoc = doc.toJSON();
  const authoredModel = JSON.stringify(headerFooter);
  for (const markupView of [
    "no-markup",
    "original",
    "all-markup",
    "no-markup",
  ] as const) {
    const resolvedDoc =
      markupView === "all-markup"
        ? doc
        : resolveStateStory(
            state,
            markupView === "original" ? "reject" : "accept",
          ).resolved;
    const expected = convertHeaderFooterPmDocToContent(
      resolvedDoc,
      400,
      metrics,
      {
        measureBlocks,
      },
    );
    for (const content of [
      convertHeaderFooterPmDocToContent(doc, 400, metrics, {
        measureBlocks,
        markupView,
      }),
      convertHeaderFooterToContent(headerFooter, 400, metrics, {
        measureBlocks,
        markupView,
      }),
    ]) {
      const texts = (value: HeaderFooterContent | undefined) =>
        value?.blocks
          .flatMap((block) =>
            block.kind === "paragraph"
              ? block.runs.map((run) =>
                  run.kind === "text" ? run.text : run.kind,
                )
              : [block.kind],
          )
          .join("");
      expect(texts(content)).toBe(texts(expected));
      expect(content?.height).toBe(expected?.height);
      expect(
        content?.blocks.every(
          (block) =>
            block.kind !== "paragraph" ||
            block.runs.every(
              (run) =>
                run.kind !== "text" ||
                markupView === "all-markup" ||
                (!run.isInsertion && !run.isDeletion),
            ),
        ),
      ).toBe(true);
    }
    expect(doc.toJSON()).toEqual(authoredDoc);
    expect(JSON.stringify(headerFooter)).toBe(authoredModel);
  }
});

test("header/footer conversion forwards tableSideBorderAlignment and forceAnchorLayoutInCell", () => {
  const storyContent: BlockContent[] = [
    {
      type: "table",
      columnWidths: [3600],
      formatting: { width: { value: 3600, type: "dxa" } },
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  type: "paragraph",
                  content: [
                    {
                      type: "run",
                      content: [
                        {
                          type: "drawing",
                          image: {
                            type: "image",
                            src: "data:image/png;base64,AA==",
                            size: { width: 914_400, height: 457_200 },
                            wrap: { type: "square" },
                            position: {
                              horizontal: { relativeTo: "page", posOffset: 0 },
                              vertical: { relativeTo: "page", posOffset: 0 },
                            },
                            anchor: { layoutInCell: false },
                          },
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
    },
  ];
  const headerFooter: HeaderFooter = {
    type: "header",
    hdrFtrType: "default",
    content: storyContent,
  };
  const pmDoc = headerFooterToProseDoc(storyContent);

  const readCompatibility = (content: HeaderFooterContent | undefined) => {
    const tableBlock = content?.blocks.find((block) => block.kind === "table");
    expect(tableBlock?.kind).toBe("table");
    if (tableBlock?.kind !== "table") {
      panic("Expected a table block");
    }
    const cellParagraph = tableBlock.rows
      .at(0)
      ?.cells.at(0)
      ?.blocks.find((block) => block.kind === "paragraph");
    expect(cellParagraph?.kind).toBe("paragraph");
    if (cellParagraph?.kind !== "paragraph") {
      panic("Expected a paragraph block inside the table cell");
    }
    const imageRun = cellParagraph.runs.find((run) => run.kind === "image");
    expect(imageRun?.kind).toBe("image");
    if (imageRun?.kind !== "image") {
      panic("Expected an image run inside the table cell");
    }
    return {
      sideBorderAlignment: tableBlock.sideBorderAlignment,
      layoutInCell: imageRun.layoutInCell,
    };
  };

  for (const [options, expected] of [
    [{}, { sideBorderAlignment: undefined, layoutInCell: false }],
    [
      { forceAnchorLayoutInCell: false },
      { sideBorderAlignment: undefined, layoutInCell: false },
    ],
    [
      {
        tableSideBorderAlignment: "gridCenter",
        forceAnchorLayoutInCell: true,
      },
      { sideBorderAlignment: "gridCenter", layoutInCell: true },
    ],
  ] as const) {
    const fromContent = convertHeaderFooterToContent(
      headerFooter,
      456,
      metrics,
      {
        ...options,
        measureBlocks,
      },
    );
    const fromPmDoc = convertHeaderFooterPmDocToContent(pmDoc, 456, metrics, {
      ...options,
      measureBlocks,
    });

    expect(readCompatibility(fromContent)).toEqual(expected);
    expect(readCompatibility(fromPmDoc)).toEqual(expected);
  }
});
