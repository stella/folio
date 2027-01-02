/**
 * Both painters draw the lines of a field whose text is settled as they draw
 * the same text in a plain run: what hangs past a line's end in one takes no
 * width in the other, whichever runs the spaces are spread over, and what
 * stands beside a tab or another script is placed alike.
 */
import { panic } from "better-result";
import {
  afterAll,
  beforeAll,
  beforeEach,
  describe,
  expect,
  test,
} from "bun:test";
import * as fc from "fast-check";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildDisplayList } from "../display-list/build/buildDisplayList";
import type { DisplayGlyphRun, DisplayPrimitive } from "../display-list/types";
import { findCollapsedLineEdgeCaretTarget } from "../layout-bridge/dom/clickToPositionDom";
import { layoutDocument } from "../layout-engine";
import { installFixedWidthProvider } from "../layout-engine/measure/__tests__/fixedWidthProvider";
import { preloadHyphenationDictionaries } from "../layout-engine/measure/hyphenationPreload";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../layout-engine/measure/measureParagraph";
import type {
  FieldTextValues,
  MeasuredFieldText,
  MeasuredLine,
  ParagraphBlock,
  ParagraphMeasure,
  Run,
  TextRun,
} from "../layout-engine/types";
import { testPageFields } from "../layout-painter/__tests__/testPageFields";
import {
  renderLine,
  renderParagraphFragment,
} from "../layout-painter/renderParagraph";
import { paintLineGrid } from "./paintLineGrid";

let releaseDom = () => {};
beforeAll(async () => {
  releaseDom = acquireHarnessDom();
  const loaded = await preloadHyphenationDictionaries(["en-US"]);
  if (loaded.isErr()) panic("The hyphenation dictionary loads.");
});
afterAll(() => releaseDom());
beforeEach(() => installFixedWidthProvider());

const ALIGNMENTS = ["left", "right", "center", "justify"] as const;
type Alignment = (typeof ALIGNMENTS)[number];

/** An 11 pt glyph of the fixed provider. */
const CHAR = ((11 * 96) / 72) * 0.5;

const FORMATS = {
  plain: {},
  underlined: { underline: true },
  inserted: { isInsertion: true },
  deleted: { isDeletion: true },
  hidden: { hidden: true },
  commented: { commentIds: [3] },
  linked: { hyperlink: { href: "#Target" } },
  large: { fontSize: 24 },
  otherFont: { fontFamily: "Courier New" },
  raised: { positionPx: 6 },
  eastAsian: { eastAsiaFontFamily: "MS Mincho" },
} satisfies Record<string, Omit<TextRun, "kind" | "text">>;

/** Formats whose spaces show at a line's edge. */
const SHOWS_EDGE_SPACES: ReadonlySet<keyof typeof FORMATS> = new Set([
  "inserted",
  "deleted",
  "hidden",
  "commented",
  "linked",
]);

type Part = {
  readonly text: string;
  readonly kind: "text" | "field" | "tab";
  readonly format?: keyof typeof FORMATS;
  /** The result a field was saved with, when it now shows another. */
  readonly cached?: string | undefined;
};

type Paragraph = {
  readonly block: ParagraphBlock;
  readonly fieldValues: FieldTextValues;
};

/** The parts as authored, or every field among them as plain text. */
const paragraph = (
  parts: readonly Part[],
  alignment: Alignment,
  as: "authored" | "text",
): Paragraph => {
  const fieldValues = new Map<number, MeasuredFieldText>();
  let pmEnd = 1;
  const runs = parts.map(({ text, kind, format = "plain", cached }): Run => {
    const pmStart = pmEnd;
    const isField = kind === "field" && as === "authored";
    pmEnd += isField || kind === "tab" ? 1 : text.length;
    const shared = {
      ...FORMATS[format],
      automaticTextSpacing: { latin: true, numbers: true },
      pmStart,
      pmEnd,
    };
    if (kind === "tab") return { ...shared, kind };
    if (!isField) return { ...shared, kind: "text", text };
    if (cached !== undefined) fieldValues.set(pmStart, { type: "fixed", text });
    return {
      ...shared,
      kind,
      fieldType: "OTHER",
      fallback: cached ?? text,
    };
  });
  return {
    block: { kind: "paragraph", id: "p", attrs: { alignment }, runs },
    fieldValues,
  };
};

/** The same paragraph where automatic hyphenation cuts its words. */
const hyphenated = ({ block, fieldValues }: Paragraph): Paragraph => ({
  block: {
    ...block,
    attrs: { ...block.attrs, automaticHyphenation: { enabled: true } },
    runs: block.runs.map((run) =>
      run.kind === "text" || run.kind === "field"
        ? { ...run, language: { val: "en-US" } }
        : run,
    ),
  },
  fieldValues,
});

const measured = (
  { block, fieldValues }: Paragraph,
  width: number,
): ParagraphMeasure => measureParagraph(block, width, { fieldValues });

/**
 * A line's markup without the places in the document its runs stand for, and
 * without the empty run text leaves where a line starts at a run's very end.
 */
const markupOf = (line: HTMLElement): string => {
  const shown = document.createElement("div");
  shown.innerHTML = line.outerHTML;
  for (const span of shown.querySelectorAll("span.layout-run-text")) {
    if (span.textContent === "") span.remove();
  }
  return shown.innerHTML.replaceAll(
    / data-(?:pm-start|pm-end|shown-end|decoration-text-offset)="[^"]*"/gu,
    "",
  );
};

/** What the page painter puts on each line. */
const pageLines = (shown: Paragraph, width: number) => {
  const { block } = shown;
  const { lines } = measured(shown, width);
  return lines.map((line: MeasuredLine, index) => {
    const element = renderLine(
      block,
      line,
      block.attrs?.alignment ?? panic("The paragraph is aligned."),
      document,
      {
        context: { ...testPageFields(), section: "body" },
        availableWidth: width,
        isLastLine: index === lines.length - 1,
        isFirstLine: index === 0,
        finalLineStretches: false,
        tabStops: [],
        leftIndentPx: 0,
        lineRightEdgePx: width,
      },
    );
    const spans = Array.from(
      element.querySelectorAll<HTMLElement>("span.layout-run-text"),
    ).filter(({ textContent }) => textContent !== "");
    return {
      markup: markupOf(element),
      width: line.width,
      lineHeight: line.lineHeight,
      boxHeight: [element.style.height, element.style.lineHeight],
      // A strut seats a line that holds only blanks.
      strut: Array.from(element.querySelectorAll<HTMLElement>("span"))
        .filter(({ textContent }) => textContent === "\u200B")
        .map(({ style }) => [style.fontSize, style.fontFamily]),
      textAlign: element.style.textAlign,
      wordSpacing: element.style.wordSpacing,
      runs: spans.map(({ textContent, style, dataset }) => ({
        text: textContent,
        takesWidth: style.fontSize !== "0" && style.fontSize !== "0px",
        seat: [
          style.fontSize,
          style.fontFamily,
          style.position,
          style.top,
          style.verticalAlign,
        ],
        side: [
          dataset["collapsedLeadingSpaces"],
          dataset["collapsedTrailingSpaces"],
          dataset["collapsedSpaceAdvance"],
        ],
      })),
    };
  });
};

const glyphRunsOf = (
  primitives: readonly DisplayPrimitive[],
): DisplayGlyphRun[] =>
  primitives.flatMap((primitive) => {
    if (primitive.kind === "glyphRun") return [primitive];
    return primitive.kind === "clipGroup"
      ? glyphRunsOf(primitive.children)
      : [];
  });

/** Every character the display list places on each line. */
const displayLines = (shown: Paragraph, width: number) => {
  const { block } = shown;
  const measure = measured(shown, width);
  const layout = layoutDocument([block], [measure], {
    pageSize: { w: width, h: 10_000 },
    margins: { top: 0, right: 0, bottom: 0, left: 0 },
  });
  const list = buildDisplayList({
    layout,
    blockLookup: new Map([[String(block.id), { block, measure }]]),
  });
  const lines = new Map<
    number,
    { text: string; x: number; end: number; baseline: number }[]
  >();
  for (const run of list.pages.flatMap(({ primitives }) =>
    glyphRunsOf(primitives),
  )) {
    const line = lines.get(run.baselineYPx) ?? [];
    lines.set(run.baselineYPx, line);
    let x = run.xPx;
    for (const [index, char] of [...run.text].entries()) {
      const end = x + (run.advancesPx[index] ?? 0);
      line.push({
        text: char,
        x: rounded(x),
        end: rounded(end),
        baseline: rounded(run.baselineYPx),
      });
      x = end;
    }
  }
  return Array.from(lines.values());
};

const rounded = (value: number): number => Math.round(value * 1000) / 1000;

type LineEnd = [name: string, parts: readonly Part[], firstLine: string];
const field = (text: string, format?: keyof typeof FORMATS): Part => ({
  kind: "field",
  text,
  ...(format === undefined ? {} : { format }),
});
const text = (value: string, format?: keyof typeof FORMATS): Part => ({
  ...field(value, format),
  kind: "text",
});

const LINE_ENDS: LineEnd[] = [
  [
    "a field wraps after its leading space",
    [text("a word"), field(" Section one")],
    "a word",
  ],
  [
    "a field that ends with a space meets one that starts with one",
    [field("a foo "), field(" barbar")],
    "a foo",
  ],
  [
    "a field is only spaces",
    [text("a word"), field("  "), text("barbar")],
    "a word",
  ],
  [
    "spaces are spread over text, field and text",
    [text("a wo "), field(" "), text(" barbar")],
    "a wo",
  ],
  [
    "spaces follow a field's word through a field and text",
    [field("a wo "), field("  "), text(" "), field(" barbar")],
    "a wo",
  ],
  [
    "a tracked space stands between",
    [field("a wo "), text(" ", "inserted"), field(" barbar")],
    "a wo  ",
  ],
  [
    "a tracked field stands between",
    [text("a wo "), field(" ", "deleted"), field(" barbar")],
    "a wo  ",
  ],
  ["the first spaces of a field fill a line", [field("  longword")], ""],
  [
    "a hidden field stands between",
    [field("a wo "), field(" ", "hidden"), text(" barbar")],
    "a wo ",
  ],
];

describe("the spaces a line ends with take no width", () => {
  const WIDTH = 9 * CHAR;
  for (const alignment of ALIGNMENTS) {
    test.each(LINE_ENDS)(`${alignment}: %s`, (_name, parts, firstLine) => {
      const block = paragraph(parts, alignment, "authored");
      const plain = paragraph(parts, alignment, "text");
      const [first] = displayLines(block, WIDTH);
      const shown = (first ?? []).filter(({ x, end }) => end > x);
      expect(shown.map((glyph) => glyph.text).join("")).toBe(firstLine);
      expect(displayLines(block, WIDTH)).toEqual(displayLines(plain, WIDTH));
      expect(pageLines(block, WIDTH)).toEqual(pageLines(plain, WIDTH));
      if (firstLine === "" || firstLine.endsWith(" ")) return;
      const spare = WIDTH - firstLine.length * CHAR;
      const start = { left: 0, right: spare, center: spare / 2, justify: 0 };
      const end = { left: -spare, right: 0, center: -spare / 2, justify: 0 };
      expect(shown.at(0)?.x).toBeCloseTo(start[alignment], 2);
      expect(shown.at(-1)?.end).toBeCloseTo(WIDTH + end[alignment], 2);
    });
  }
});

test("a field that opens a wrapped line gives its first spaces no width", () => {
  const linesOf = (kind: "text" | "field") => {
    const parts = [text("ab"), { ...field("  cd"), kind }];
    const shown = paragraph(parts, "right", "authored");
    const { block } = shown;
    const fieldText = new Map([
      [1, { type: "fixed" as const, text: "  cd", piece: { from: 0 } }],
    ]);
    const line: MeasuredLine = {
      ...itemAt(measured(shown, 400).lines, 0),
      fromRun: 1,
      fromChar: 0,
      toRun: 1,
      toChar: kind === "field" ? 1 : 4,
      ...(kind === "field" ? { fieldText } : {}),
    };
    const element = renderLine(block, line, "right", document, {
      context: { ...testPageFields(), section: "body" },
      availableWidth: 400,
      isLastLine: true,
      isFirstLine: false,
      finalLineStretches: false,
      tabStops: [],
      leftIndentPx: 0,
    });
    return Array.from(
      element.querySelectorAll<HTMLElement>("span.layout-run-text"),
    );
  };
  const shown = (spans: HTMLElement[]) =>
    spans.map(({ textContent, dataset }) => [
      textContent,
      dataset["collapsedLeadingSpaces"],
    ]);
  expect(shown(linesOf("field"))).toEqual([
    ["  ", "true"],
    ["cd", undefined],
  ]);
  expect(shown(linesOf("field"))).toEqual(shown(linesOf("text")));
  expect(linesOf("field")[1]?.dataset["decorationTextOffset"]).toBe("2");
});

test("a field whose spaces hang keeps its two ends", () => {
  const START = 7;
  const END = START + 1;
  const blockOf = (result: string): ParagraphBlock => ({
    kind: "paragraph",
    id: "p",
    runs: [
      { kind: "text", text: "a word", pmStart: 1, pmEnd: START },
      {
        kind: "field",
        fieldType: "OTHER",
        fallback: result,
        pmStart: START,
        pmEnd: END,
      },
      { kind: "text", text: "barbar", pmStart: END, pmEnd: END + 6 },
    ],
  });
  const caretsOn = (result: string) => {
    const block = blockOf(result);
    const { lines } = measured(
      { block, fieldValues: NO_FIELD_VALUES },
      9 * CHAR,
    );
    const { painted, release } = paintLineGrid(block, lines);
    try {
      const spans = itemAt(painted, 0).spans;
      const caret = (position: number) => {
        const found = findCollapsedLineEdgeCaretTarget(spans, position);
        return found?.span.textContent;
      };
      return { start: caret(START), end: caret(END) };
    } finally {
      release();
    }
  };
  // The whole field, or only its first end, is at the end of the line.
  expect(caretsOn("  ")).toEqual({ start: "  ", end: "  " });
  expect(caretsOn(" Section")).toEqual({ start: " ", end: undefined });
});

test.each(["large", "otherFont", "raised"] as const)(
  "a blank %s field inside a line leaves its words on their baseline",
  (format) => {
    const parts = [text("ab"), field("  ", format), text("cd")];
    const WIDTH = 40 * CHAR;
    const block = paragraph(parts, "left", "authored");
    const plain = paragraph(parts, "left", "text");
    const [line] = pageLines(block, WIDTH);
    expect(line?.runs[1]?.seat.slice(2)).not.toEqual(["", "", ""]);
    expect(pageLines(block, WIDTH)).toEqual(pageLines(plain, WIDTH));
    expect(displayLines(block, WIDTH)).toEqual(displayLines(plain, WIDTH));
  },
);

test("a line of only a field's blanks is seated as the same text is", () => {
  const parts = [field("  longword", "large"), text("cd")];
  const WIDTH = 18 * CHAR;
  const lines = pageLines(paragraph(parts, "left", "authored"), WIDTH);
  expect(lines[0]?.runs.map((run) => run.text)).toEqual(["  "]);
  expect(lines).toEqual(pageLines(paragraph(parts, "left", "text"), WIDTH));
});

const TAB: Part = { kind: "tab", text: "\t" };

const PLACED_ALIKE: [
  name: string,
  parts: readonly Part[],
  alignment: Alignment,
  columns: number,
][] = [
  [
    "a line of blanks beside a field saved with a blank result",
    [field("    "), { ...field("xxxx"), cached: " " }],
    "left",
    4,
  ],
  [
    "a field that starts with a space after a justified line's last tab",
    [text("ab"), TAB, field("  cd ef"), text(" gh ijklmnop")],
    "justify",
    20,
  ],
  [
    "a field that ends in another script than the text after it",
    [field("中"), text("A")],
    "center",
    20,
  ],
  [
    "a field that starts in another script than the text before it",
    [text("中"), field("1")],
    "right",
    20,
  ],
  [
    "a field of two scripts in two fonts after a tab",
    [TAB, field("A中B", "eastAsian"), field("中")],
    "left",
    20,
  ],
];

test.each(PLACED_ALIKE)(
  "%s is placed as text",
  (_name, parts, alignment, columns) => {
    const block = paragraph(parts, alignment, "authored");
    const plain = paragraph(parts, alignment, "text");
    const width = columns * CHAR;
    expect(displayLines(block, width)).toEqual(displayLines(plain, width));
    expect(pageLines(block, width)).toEqual(pageLines(plain, width));
  },
);

test("a field's word cut at a line's end shows its hyphen", () => {
  const parts = [text("ab "), field("hyphenation", "raised"), text(" cd")];
  const width = 11 * CHAR;
  const linesOf = (as: "authored" | "text") =>
    pageLines(hyphenated(paragraph(parts, "left", as)), width);
  const lines = linesOf("authored");
  expect(lines[0]?.runs.at(-1)?.text).toBe("-");
  expect(lines).toEqual(linesOf("text"));
});

test("a shown address a field spreads over lines keeps its direction", () => {
  const address = "https://example.test/a-path-that-wraps";
  const width = 20 * CHAR;
  const directions = (as: "authored" | "text") => {
    const shown = paragraph([field(address, "linked")], "right", as);
    const block = { ...shown.block, attrs: { bidi: true } };
    const measure = measured({ ...shown, block }, width);
    const element = renderParagraphFragment(
      {
        kind: "paragraph",
        blockId: block.id,
        x: 0,
        y: 0,
        width,
        height: measure.totalHeight,
        fromLine: 0,
        toLine: measure.lines.length,
      },
      block,
      measure,
      { ...testPageFields(), section: "body" },
    );
    return Array.from(element.querySelectorAll("a")).map(({ dir }) => dir);
  };
  expect(directions("authored")).toEqual(["ltr", "ltr"]);
  expect(directions("text")).toEqual(["ltr", "ltr"]);
});

test.each([
  ["the saved result", "123", "123", 0],
  ["another first character", " 123", "123", undefined],
  ["a shorter one", "1234", "123", undefined],
] as const)(
  "a field that shows %s is marked only at its own characters",
  (_name, cached, shown, textOffset) => {
    const { block, fieldValues } = paragraph(
      [{ ...field(shown), cached }],
      "left",
      "authored",
    );
    const measure = measured({ block, fieldValues }, 400);
    const layout = layoutDocument([block], [measure], {
      pageSize: { w: 400, h: 400 },
      margins: { top: 0, right: 0, bottom: 0, left: 0 },
    });
    const { pages } = buildDisplayList({
      layout,
      blockLookup: new Map([[String(block.id), { block, measure }]]),
    });
    const [run] = pages.flatMap(({ primitives }) => glyphRunsOf(primitives));
    expect(run?.text).toBe(shown);
    expect(run?.decorationRange?.textOffset).toBe(textOffset);
  },
);

const formats = fc.oneof(
  { weight: 5, arbitrary: fc.constant<keyof typeof FORMATS>("plain") },
  {
    weight: 2,
    arbitrary: fc.constantFrom<(keyof typeof FORMATS)[]>(
      "large",
      "otherFont",
      "raised",
      "eastAsian",
    ),
  },
  {
    weight: 1,
    arbitrary: fc.constantFrom<(keyof typeof FORMATS)[]>(
      "underlined",
      "inserted",
      "deleted",
      "hidden",
      "commented",
      "linked",
    ),
  },
);
const words: fc.Arbitrary<Part> = fc.record({
  text: fc
    .array(
      fc.constantFrom(
        " ",
        " ",
        "\u2002",
        "a",
        "word",
        "longer",
        "bar baz",
        "hyphenation",
        "information",
        "中文",
        "1",
      ),
      {
        minLength: 1,
        maxLength: 6,
      },
    )
    .map((pieces) => pieces.join("")),
  kind: fc.constantFrom("field", "field", "text"),
  format: formats,
  cached: fc.option(fc.constantFrom(" ", "", "a"), { freq: 4, nil: undefined }),
});
const part = fc.oneof(
  { weight: 6, arbitrary: words },
  { weight: 1, arbitrary: fc.constant(TAB) },
);

test(
  "fields are painted as the same words in plain text",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(part, { minLength: 1, maxLength: 6 }),
        fc.constantFrom(...ALIGNMENTS),
        fc.integer({ min: 5, max: 40 }),
        fc.boolean(),
        (parts, alignment, columns, hyphenates) => {
          // A paragraph that shows nothing keeps its fields' own boxes.
          fc.pre(parts.some((shown) => shown.text.trim() !== ""));
          const width = columns * CHAR;
          const shownAs = (as: "authored" | "text") => {
            const shown = paragraph(parts, alignment, as);
            return hyphenates ? hyphenated(shown) : shown;
          };
          const authored = shownAs("authored");
          const plain = shownAs("text");
          expect(displayLines(authored, width)).toEqual(
            displayLines(plain, width),
          );
          expect(pageLines(authored, width)).toEqual(pageLines(plain, width));

          // What is measured as hanging is what is painted at no width.
          if (
            parts.some(
              ({ kind, format }) =>
                kind === "tab" ||
                (format !== undefined &&
                  (format === "raised" || SHOWS_EDGE_SPACES.has(format))),
            ) ||
            alignment === "justify" ||
            hyphenates
          )
            return;
          const { lines } = measured(authored, width);
          for (const [index, line] of displayLines(authored, width).entries()) {
            const painted = line.reduce((sum, { x, end }) => sum + end - x, 0);
            expect(painted).toBeCloseTo(lines[index]?.width ?? -1, 1);
          }
        },
      ),
      { id: "painted-field-lines", numRuns: 300 },
    );
  },
  propertyTestTimeout(60_000),
);
