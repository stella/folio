import { expect, test } from "bun:test";

import { buildDocumentFontFacts } from "../../fonts/documentFontFacts";
import type { ParagraphBlock, ParagraphMeasure } from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import {
  clearAllCaches,
  clearParagraphMeasureCache,
  clearTextWidthCache,
  getCachedParagraphMeasure,
  getCachedTextWidth,
  getParagraphCacheSize,
  getTextCacheSize,
  hashParagraphBlock,
  restoreDefaultCacheSizes,
  serializeParagraphBlock,
  setCachedParagraphMeasure,
  setCachedTextWidth,
  setTextCacheSize,
} from "./cache";
import { measureBlock } from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";

test("paragraph cache evicts by retained bytes before reaching its entry limit", () => {
  clearParagraphMeasureCache();
  const paragraph = (index: number) =>
    ({
      kind: "paragraph",
      id: String(index),
      runs: [{ kind: "text", text: `paragraph ${String(index)}` }],
    }) as const satisfies ParagraphBlock;
  const line = {
    fromRun: 0,
    fromChar: 0,
    toRun: 0,
    toChar: 1,
    width: 1,
    ascent: 1,
    descent: 1,
    lineHeight: 2,
  };
  const measure = {
    kind: "paragraph",
    lines: Array.from({ length: 4096 }, () => line),
    totalHeight: 8192,
  } satisfies ParagraphMeasure;

  try {
    for (let index = 0; index < 40; index += 1) {
      setCachedParagraphMeasure(paragraph(index), 100, measure);
    }
    expect(getParagraphCacheSize()).toBeLessThan(40);
    expect(getCachedParagraphMeasure(paragraph(0), 100)).toBeUndefined();
    expect(getCachedParagraphMeasure(paragraph(39), 100)).toBe(measure);
  } finally {
    clearParagraphMeasureCache();
  }
});

test("a paragraph's cache key and retained bytes do not grow with its text", () => {
  clearParagraphMeasureCache();
  const paragraph = (index: number, length: number) =>
    ({
      kind: "paragraph",
      id: String(index),
      runs: [{ kind: "text", text: `${String(index)}${"a".repeat(length)}` }],
    }) as const satisfies ParagraphBlock;
  const measure = {
    kind: "paragraph",
    lines: [],
    totalHeight: 0,
  } satisfies ParagraphMeasure;

  try {
    expect(hashParagraphBlock(paragraph(0, 256 * 1024))).toHaveLength(
      hashParagraphBlock(paragraph(0, 1)).length,
    );
    // Forty quarter-megabyte paragraphs keep only their measures and keys.
    for (let index = 0; index < 40; index += 1) {
      setCachedParagraphMeasure(paragraph(index, 256 * 1024), 100, measure);
    }
    expect(getParagraphCacheSize()).toBe(40);
    expect(getCachedParagraphMeasure(paragraph(0, 256 * 1024), 100)).toBe(
      measure,
    );
  } finally {
    clearParagraphMeasureCache();
  }
});

test("replacing and clearing paragraph entries releases their accounted bytes", () => {
  clearParagraphMeasureCache();
  const block = {
    kind: "paragraph",
    id: "replaced",
    runs: [{ kind: "text", text: "a".repeat(256 * 1024) }],
  } as const satisfies ParagraphBlock;
  const measure = {
    kind: "paragraph",
    lines: [],
    totalHeight: 0,
  } satisfies ParagraphMeasure;

  try {
    for (let index = 0; index < 40; index += 1) {
      setCachedParagraphMeasure(block, 100, measure);
    }
    expect(getParagraphCacheSize()).toBe(1);
    expect(getCachedParagraphMeasure(block, 100)).toBe(measure);
    clearParagraphMeasureCache();
    setCachedParagraphMeasure(block, 100, measure);
    expect(getCachedParagraphMeasure(block, 100)).toBe(measure);
  } finally {
    clearParagraphMeasureCache();
  }
});

const measureParagraphBlock = (block: ParagraphBlock, width: number) => {
  const measure = measureBlock(block, width, NO_FIELD_VALUES);
  if (measure.kind !== "paragraph") {
    throw new Error("expected paragraph measure");
  }
  return measure;
};

const expectCachedMeasurementsMatchFreshInBothOrders = (
  first: ParagraphBlock,
  second: ParagraphBlock,
  width: number,
): void => {
  clearAllCaches();
  const freshFirst = measureParagraphBlock(first, width);
  clearAllCaches();
  const freshSecond = measureParagraphBlock(second, width);
  expect(freshFirst).not.toEqual(freshSecond);

  clearAllCaches();
  expect(measureParagraphBlock(first, width)).toEqual(freshFirst);
  expect(measureParagraphBlock(second, width)).toEqual(freshSecond);

  clearAllCaches();
  expect(measureParagraphBlock(second, width)).toEqual(freshSecond);
  expect(measureParagraphBlock(first, width)).toEqual(freshFirst);
};

test("widths stay separate across text boundaries, fonts and spacing", () => {
  clearTextWidthCache();
  for (const text of ["x", "🌍", "a|b:c"]) {
    setCachedTextWidth(text, "11px A|12px B", 0, 10);
    setCachedTextWidth(`${text}|11px A`, "12px B", 0, 20);
    setCachedTextWidth(text, "11px A|12px B", 0.5, 30);
    expect(getCachedTextWidth(text, "11px A|12px B", 0)).toBe(10);
    expect(getCachedTextWidth(`${text}|11px A`, "12px B", 0)).toBe(20);
    expect(getCachedTextWidth(text, "11px A|12px B", 0.5)).toBe(30);
  }
  clearTextWidthCache();
  expect(getCachedTextWidth("a|b:c", "11px A|12px B", 0.5)).toBeUndefined();
});

test("replacing a width preserves its place in the shared eviction order", () => {
  clearTextWidthCache();
  setTextCacheSize(2);
  try {
    setCachedTextWidth("a", "first", 0, 1);
    setCachedTextWidth("b", "second", 0, 2);
    setCachedTextWidth("a", "first", 0, 3);
    expect(getTextCacheSize()).toBe(2);
    expect(getCachedTextWidth("a", "first", 0)).toBe(3);
    setTextCacheSize(1);
    expect(getCachedTextWidth("a", "first", 0)).toBeUndefined();
    expect(getCachedTextWidth("b", "second", 0)).toBe(2);
    setCachedTextWidth("a", "first", 0, 4);
    expect(getCachedTextWidth("a", "first", 0)).toBe(4);
    expect(getCachedTextWidth("b", "second", 0)).toBeUndefined();
  } finally {
    restoreDefaultCacheSizes();
    clearTextWidthCache();
  }
});

test("text width cache retains frequently reused entries when it evicts", () => {
  clearTextWidthCache();
  setTextCacheSize(2);
  try {
    setCachedTextWidth("hot", "16px Arial", 0, 1);
    setCachedTextWidth("cold", "16px Arial", 0, 2);

    for (let hit = 0; hit < 32; hit += 1) {
      expect(getCachedTextWidth("hot", "16px Arial", 0)).toBe(1);
    }
    setCachedTextWidth("new", "16px Arial", 0, 3);

    expect(getCachedTextWidth("hot", "16px Arial", 0)).toBe(1);
    expect(getCachedTextWidth("cold", "16px Arial", 0)).toBeUndefined();
    expect(getCachedTextWidth("new", "16px Arial", 0)).toBe(3);
    expect(getTextCacheSize()).toBe(2);
  } finally {
    restoreDefaultCacheSizes();
    clearTextWidthCache();
  }
});

test("paragraph cache keys include complex-script list marker formatting", () => {
  const paragraphWithMarkerSize = (
    complexScriptFontSize: number,
  ): ParagraphBlock => ({
    kind: "paragraph",
    id: "list-item",
    runs: [{ kind: "text", text: "بند" }],
    attrs: {
      listMarker: "ا.",
      listMarkerFormatting: {
        complexScriptFontFamily: "Traditional Arabic",
        complexScriptFontSize,
      },
    },
  });

  expect(hashParagraphBlock(paragraphWithMarkerSize(12))).not.toBe(
    hashParagraphBlock(paragraphWithMarkerSize(18)),
  );
});

test("paragraph cache keys include the independent hAnsi font slot", () => {
  const paragraph = {
    kind: "paragraph",
    id: "hansi-slot",
    runs: [
      {
        kind: "text",
        text: "é",
        fontFamily: "Arial",
        hAnsiFontFamily: "Times New Roman",
      },
    ],
  } as const satisfies ParagraphBlock;

  expect(hashParagraphBlock(paragraph)).not.toBe(
    hashParagraphBlock({
      ...paragraph,
      runs: [{ ...paragraph.runs[0], hAnsiFontFamily: "Georgia" }],
    }),
  );
});

test("paragraph cache keys include hAnsi list marker formatting", () => {
  const paragraph = {
    kind: "paragraph",
    id: "hansi-list-marker",
    runs: [{ kind: "text", text: "body" }],
    attrs: {
      listMarker: "é.",
      listMarkerFormatting: {
        fontFamily: "Arial",
        hAnsiFontFamily: "Times New Roman",
      },
    },
  } as const satisfies ParagraphBlock;

  expect(hashParagraphBlock(paragraph)).not.toBe(
    hashParagraphBlock({
      ...paragraph,
      attrs: {
        ...paragraph.attrs,
        listMarkerFormatting: {
          ...paragraph.attrs.listMarkerFormatting,
          hAnsiFontFamily: "Georgia",
        },
      },
    }),
  );
});

test("paragraph cache keys include list paragraph mark font size", () => {
  const paragraph = {
    kind: "paragraph",
    id: "list-paragraph-mark",
    runs: [
      { kind: "text", text: "aaaa aaaa", fontFamily: "Aptos", fontSize: 10.5 },
    ],
    attrs: {
      defaultFontSize: 10.5,
      defaultFontFamily: "Aptos",
      listMarker: "\u2022",
      listMarkerSuffix: "nothing",
      listParagraphMarkFontSize: 11,
    },
  } as const satisfies ParagraphBlock;

  expect(hashParagraphBlock(paragraph)).not.toBe(
    hashParagraphBlock({
      ...paragraph,
      attrs: { ...paragraph.attrs, listParagraphMarkFontSize: 18 },
    }),
  );
});

test("paragraph cache keys include every tab layout input", () => {
  const paragraph = {
    kind: "paragraph",
    id: "tab-layout",
    runs: [
      { kind: "text", text: "A" },
      { kind: "tab" },
      { kind: "text", text: "B" },
    ],
    attrs: {
      bidi: true,
      defaultTabStopTwips: 720,
      tabs: [
        { val: "start", pos: 1500, leader: "dot" },
        { val: "end", pos: 3000, leader: "hyphen" },
      ],
    },
  } as const satisfies ParagraphBlock;
  const hash = hashParagraphBlock(paragraph);

  expect(
    hashParagraphBlock({
      ...paragraph,
      attrs: { ...paragraph.attrs, bidi: false },
    }),
  ).not.toBe(hash);
  expect(
    hashParagraphBlock({
      ...paragraph,
      attrs: { ...paragraph.attrs, defaultTabStopTwips: 1440 },
    }),
  ).not.toBe(hash);
  expect(
    hashParagraphBlock({
      ...paragraph,
      attrs: {
        ...paragraph.attrs,
        tabs: [
          { val: "start", pos: 1501, leader: "dot" },
          { val: "end", pos: 3000, leader: "hyphen" },
        ],
      },
    }),
  ).not.toBe(hash);
  expect(
    hashParagraphBlock({
      ...paragraph,
      attrs: {
        ...paragraph.attrs,
        tabs: [
          { val: "center", pos: 1500, leader: "dot" },
          { val: "end", pos: 3000, leader: "hyphen" },
        ],
      },
    }),
  ).not.toBe(hash);
  expect(
    hashParagraphBlock({
      ...paragraph,
      attrs: {
        ...paragraph.attrs,
        tabs: [
          { val: "start", pos: 1500, leader: "underscore" },
          { val: "end", pos: 3000, leader: "hyphen" },
        ],
      },
    }),
  ).not.toBe(hash);
  expect(
    hashParagraphBlock({
      ...paragraph,
      attrs: { ...paragraph.attrs, tabs: paragraph.attrs.tabs.toReversed() },
    }),
  ).not.toBe(hash);
});

test("paragraph cache is order-independent across distinct tab stops", () => {
  withFakeTextMeasure(
    () => {
      const measureWidth = (position: number): number => {
        const measure = measureBlock(
          {
            kind: "paragraph",
            id: `tab-${position}`,
            runs: [
              { kind: "text", text: "A", fontSize: 11 },
              { kind: "tab" },
              { kind: "text", text: "B", fontSize: 11 },
            ],
            attrs: { tabs: [{ val: "start", pos: position }] },
          },
          400,
          NO_FIELD_VALUES,
        );
        if (measure.kind !== "paragraph") {
          throw new Error("expected paragraph measure");
        }
        return measure.lines.at(0)?.width ?? 0;
      };

      expect([measureWidth(1500), measureWidth(3000)]).toEqual([105, 205]);
      clearAllCaches();
      expect([measureWidth(3000), measureWidth(1500)]).toEqual([205, 105]);
    },
    { charWidth: fixedCharWidth(5) },
  );
});

test("paragraph cache is order-independent across list paragraph mark sizes", () => {
  withFakeTextMeasure(
    () => {
      const measureLastLineHeight = (
        listParagraphMarkFontSize: number,
      ): number => {
        const measure = measureBlock(
          {
            kind: "paragraph",
            id: `list-paragraph-mark-${listParagraphMarkFontSize}`,
            runs: [
              {
                kind: "text",
                text: "aaaa aaaa",
                fontFamily: "Aptos",
                fontSize: 10.5,
              },
            ],
            attrs: {
              defaultFontSize: 10.5,
              defaultFontFamily: "Aptos",
              listMarker: "\u2022",
              listMarkerSuffix: "nothing",
              listParagraphMarkFontSize,
            },
          },
          60,
          NO_FIELD_VALUES,
        );
        if (measure.kind !== "paragraph") {
          throw new Error("expected paragraph measure");
        }
        return measure.lines.at(-1)?.lineHeight ?? 0;
      };

      const smallThenLarge = [
        measureLastLineHeight(11),
        measureLastLineHeight(18),
      ];
      expect(smallThenLarge[1]).toBeGreaterThan(smallThenLarge[0] ?? 0);
      clearAllCaches();
      const largeThenSmall = [
        measureLastLineHeight(18),
        measureLastLineHeight(11),
      ];
      expect(largeThenSmall).toEqual(smallThenLarge.toReversed());
    },
    { charWidth: fixedCharWidth(10) },
  );
});

test("paragraph cache preserves line spacing units", () => {
  withFakeTextMeasure(() => {
    const paragraph = {
      kind: "paragraph",
      id: "spacing-unit",
      runs: [{ kind: "text", text: "Arabic", fontSize: 10 }],
      attrs: { spacing: { line: 2, lineRule: "auto", lineUnit: "multiplier" } },
    } as const satisfies ParagraphBlock;

    expectCachedMeasurementsMatchFreshInBothOrders(
      paragraph,
      {
        ...paragraph,
        attrs: { spacing: { ...paragraph.attrs.spacing, lineUnit: "px" } },
      },
      200,
    );
  });
});

test("paragraph cache preserves field, math, and rendered-break runs", () => {
  withFakeTextMeasure(() => {
    const field = {
      kind: "paragraph",
      id: "field",
      runs: [
        { kind: "field", fieldType: "OTHER", fallback: "1", fontSize: 11 },
      ],
    } as const satisfies ParagraphBlock;
    expectCachedMeasurementsMatchFreshInBothOrders(
      field,
      { ...field, runs: [{ ...field.runs[0], fallback: "123456789" }] },
      200,
    );

    const math = {
      kind: "paragraph",
      id: "math",
      runs: [
        {
          kind: "math",
          display: "inline",
          ommlXml: "<m:oMath/>",
          plainText: "x",
          fontSize: 11,
        },
      ],
    } as const satisfies ParagraphBlock;
    expectCachedMeasurementsMatchFreshInBothOrders(
      math,
      { ...math, runs: [{ ...math.runs[0], plainText: "x + y + z" }] },
      200,
    );

    const textRuns = [
      { kind: "text", text: "A", fontSize: 11 },
      { kind: "text", text: "B", fontSize: 11 },
    ] as const;
    const plain = {
      kind: "paragraph",
      id: "plain",
      runs: [...textRuns],
    } as const satisfies ParagraphBlock;
    const withRenderedBreak = {
      ...plain,
      runs: [textRuns[0], { kind: "renderedPageBreak" }, textRuns[1]],
    } as const satisfies ParagraphBlock;
    expectCachedMeasurementsMatchFreshInBothOrders(
      plain,
      withRenderedBreak,
      200,
    );
  });
});

test("paragraph cache preserves tab geometry and break typography", () => {
  withFakeTextMeasure(() => {
    const tab = {
      kind: "paragraph",
      id: "tab-geometry",
      attrs: { tabs: [{ val: "start", pos: 480 }] },
      runs: [{ kind: "tab", fontFamily: "Aptos", fontSize: 10 }],
    } as const satisfies ParagraphBlock;
    expectCachedMeasurementsMatchFreshInBothOrders(
      tab,
      { ...tab, attrs: { tabs: [{ val: "start", pos: 960 }] } },
      200,
    );
    const smallBreak = {
      kind: "paragraph",
      id: "break-typography",
      runs: [{ kind: "lineBreak", fontFamily: "Aptos", fontSize: 10 }],
    } as const satisfies ParagraphBlock;
    expectCachedMeasurementsMatchFreshInBothOrders(
      smallBreak,
      { ...smallBreak, runs: [{ ...smallBreak.runs[0], fontSize: 30 }] },
      200,
    );
  });
});

test("paragraph cache preserves image measurement geometry without source payloads", () => {
  withFakeTextMeasure(() => {
    const inlineImage = {
      kind: "paragraph",
      id: "inline-image",
      runs: [
        {
          kind: "image",
          src: "data:image/png;base64,large-payload-a",
          width: 40,
          height: 20,
        },
      ],
    } as const satisfies ParagraphBlock;
    const rotatedImage = {
      ...inlineImage,
      runs: [{ ...inlineImage.runs[0], transform: "rotate(90deg)" }],
    } as const satisfies ParagraphBlock;
    expectCachedMeasurementsMatchFreshInBothOrders(
      inlineImage,
      rotatedImage,
      200,
    );

    const compactBlockImage = {
      ...inlineImage,
      runs: [
        {
          ...inlineImage.runs[0],
          displayMode: "block",
          distTop: 6,
          distBottom: 6,
        },
      ],
    } as const satisfies ParagraphBlock;
    const spacedBlockImage = {
      ...compactBlockImage,
      runs: [{ ...compactBlockImage.runs[0], distTop: 20, distBottom: 20 }],
    } as const satisfies ParagraphBlock;
    expectCachedMeasurementsMatchFreshInBothOrders(
      compactBlockImage,
      spacedBlockImage,
      200,
    );

    expect(hashParagraphBlock(inlineImage)).toBe(
      hashParagraphBlock({
        ...inlineImage,
        runs: [
          {
            ...inlineImage.runs[0],
            src: "data:image/png;base64,large-payload-b",
          },
        ],
      }),
    );
  });
});

test("embedded font cache identity is content-based and stores each map once per paragraph", () => {
  const first = new Map([
    ["Calibri", "folio-embedded-one-Calibri"],
    ["Cambria", "folio-embedded-one-Cambria"],
  ]);
  const equal = new Map([...first].reverse());
  const different = new Map([
    ["Calibri", "folio-embedded-two-Calibri"],
    ["Cambria", "folio-embedded-two-Cambria"],
  ]);
  const paragraph = (
    families: ReadonlyMap<string, string>,
  ): ParagraphBlock => ({
    kind: "paragraph",
    id: "p",
    attrs: { embeddedFontFamilyMap: families },
    runs: Array.from({ length: 100 }, () => ({
      kind: "text",
      text: "text",
      fontFamily: "Calibri",
      embeddedFontFamilyMap: families,
    })),
  });
  const firstKey = hashParagraphBlock(paragraph(first));
  expect(firstKey).toBe(hashParagraphBlock(paragraph(equal)));
  expect(firstKey).not.toBe(hashParagraphBlock(paragraph(different)));
  const contract = serializeParagraphBlock(paragraph(first));
  expect(JSON.parse(contract)).toHaveProperty("fontContexts", [
    expect.any(String),
  ]);
  expect(contract).not.toContain("folio-embedded-one-Calibri");
});

test("document font facts cache keys use content fingerprints", () => {
  const serifFacts = buildDocumentFontFacts({
    fonts: [{ name: "LedgerFace", family: "roman" }],
  });
  const sansFacts = buildDocumentFontFacts({
    fonts: [{ name: "LedgerFace", family: "swiss" }],
  });
  const equalSerifFacts = buildDocumentFontFacts({
    fonts: [{ name: "LedgerFace", family: "roman" }],
  });
  if (!serifFacts || !sansFacts || !equalSerifFacts) {
    throw new Error("Expected document font facts");
  }
  const blockWithFacts = (
    documentFontFacts: NonNullable<typeof serifFacts>,
  ): ParagraphBlock => ({
    kind: "paragraph",
    id: "p",
    runs: [
      {
        kind: "text",
        text: "text",
        fontFamily: "LedgerFace",
        documentFontFacts,
      },
    ],
  });

  expect(hashParagraphBlock(blockWithFacts(serifFacts))).not.toBe(
    hashParagraphBlock(blockWithFacts(sansFacts)),
  );
  expect(hashParagraphBlock(blockWithFacts(serifFacts))).toBe(
    hashParagraphBlock(blockWithFacts(equalSerifFacts)),
  );
});

test("a paragraph an edit only moved keeps its cached measurement", () => {
  withFakeTextMeasure(
    () => {
      const at = (shift: number) =>
        ({
          kind: "paragraph",
          id: "moved",
          pmStart: 40 + shift,
          pmEnd: 80 + shift,
          runs: [
            {
              kind: "text",
              text: "Moved words",
              pmStart: 41 + shift,
              pmEnd: 52 + shift,
            },
            { kind: "tab", pmStart: 52 + shift, pmEnd: 53 + shift },
            { kind: "lineBreak", pmStart: 53 + shift, pmEnd: 54 + shift },
            {
              kind: "field",
              fieldType: "OTHER",
              fallback: "7",
              pmStart: 54 + shift,
              pmEnd: 55 + shift,
            },
            {
              kind: "text",
              text: "after",
              pmStart: 55 + shift,
              pmEnd: 60 + shift,
            },
          ],
        }) as const satisfies ParagraphBlock;
      clearAllCaches();
      const fresh = measureParagraphBlock(at(1), 200);
      clearAllCaches();
      const measured = measureParagraphBlock(at(0), 200);
      expect(measured).toEqual(fresh);
      expect(hashParagraphBlock(at(1))).toBe(hashParagraphBlock(at(0)));
      expect(getCachedParagraphMeasure(at(1), 200)).toBe(measured);
      const edited = {
        ...at(1),
        runs: [{ kind: "text", text: "Moved wordsx" }],
      } as const satisfies ParagraphBlock;
      expect(getCachedParagraphMeasure(edited, 200)).toBeUndefined();
      clearAllCaches();
    },
    { charWidth: fixedCharWidth(7) },
  );
});
