/**
 * Both painters draw the lines of a field whose text is settled as they draw
 * the same text in a plain run: what hangs past a line's end in one takes no
 * width in the other, whichever runs the spaces are spread over.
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
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../layout-engine/measure/measureParagraph";
import type {
  MeasuredLine,
  ParagraphBlock,
  Run,
  TextRun,
} from "../layout-engine/types";
import { testPageFields } from "../layout-painter/__tests__/testPageFields";
import { renderLine } from "../layout-painter/renderParagraph";
import { paintLineGrid } from "./paintLineGrid";

let releaseDom = () => {};
beforeAll(() => {
  releaseDom = acquireHarnessDom();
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
} satisfies Record<string, Omit<TextRun, "kind" | "text">>;

type Part = {
  readonly text: string;
  readonly kind: "text" | "field";
  readonly format?: keyof typeof FORMATS;
};

/** The parts as authored, or every one of them as plain text. */
const paragraph = (
  parts: readonly Part[],
  alignment: Alignment,
  as: "authored" | "text",
): ParagraphBlock => ({
  kind: "paragraph",
  id: "p",
  attrs: { alignment },
  runs: parts.map(({ text, kind, format = "plain" }): Run => {
    const shared = FORMATS[format];
    return kind === "field" && as === "authored"
      ? { ...shared, kind: "field", fieldType: "OTHER", fallback: text }
      : { ...shared, kind: "text", text };
  }),
});

const measured = (block: ParagraphBlock, width: number) =>
  measureParagraph(block, width, { fieldValues: NO_FIELD_VALUES });

/** What the page painter puts on each line. */
const pageLines = (block: ParagraphBlock, width: number) => {
  const { lines } = measured(block, width);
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
    );
    return {
      width: line.width,
      textAlign: element.style.textAlign,
      wordSpacing: element.style.wordSpacing,
      runs: spans.map(({ textContent, style, dataset }) => ({
        text: textContent,
        takesWidth: style.fontSize !== "0" && style.fontSize !== "0px",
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
const displayLines = (block: ParagraphBlock, width: number) => {
  const measure = measured(block, width);
  const layout = layoutDocument([block], [measure], {
    pageSize: { w: width, h: 10_000 },
    margins: { top: 0, right: 0, bottom: 0, left: 0 },
  });
  const list = buildDisplayList({
    layout,
    blockLookup: new Map([[String(block.id), { block, measure }]]),
  });
  const lines = new Map<number, { text: string; x: number; end: number }[]>();
  for (const run of list.pages.flatMap(({ primitives }) =>
    glyphRunsOf(primitives),
  )) {
    const line = lines.get(run.baselineYPx) ?? [];
    lines.set(run.baselineYPx, line);
    let x = run.xPx;
    for (const [index, char] of [...run.text].entries()) {
      const end = x + (run.advancesPx[index] ?? 0);
      line.push({ text: char, x: rounded(x), end: rounded(end) });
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
    const block = paragraph(parts, "right", "authored");
    const fieldText = new Map([[1, { type: "fixed" as const, text: "  cd" }]]);
    const line: MeasuredLine = {
      ...itemAt(measured(block, 400).lines, 0),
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
    const { lines } = measured(block, 9 * CHAR);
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

const formats = fc.oneof(
  { weight: 5, arbitrary: fc.constant<keyof typeof FORMATS>("plain") },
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
const part: fc.Arbitrary<Part> = fc.record({
  text: fc
    .array(fc.constantFrom(" ", " ", "a", "word", "longer", "bar baz"), {
      minLength: 1,
      maxLength: 6,
    })
    .map((pieces) => pieces.join("")),
  kind: fc.constantFrom("field", "field", "text"),
  format: formats,
});

test(
  "fields are painted as the same words in plain text",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(part, { minLength: 1, maxLength: 6 }),
        fc.constantFrom(...ALIGNMENTS),
        fc.integer({ min: 5, max: 40 }),
        (parts, alignment, columns) => {
          // A paragraph that shows nothing keeps its fields' own boxes.
          fc.pre(parts.some((shown) => shown.text.trim() !== ""));
          const width = columns * CHAR;
          const authored = paragraph(parts, alignment, "authored");
          const plain = paragraph(parts, alignment, "text");
          expect(displayLines(authored, width)).toEqual(
            displayLines(plain, width),
          );
          expect(pageLines(authored, width)).toEqual(pageLines(plain, width));

          // What is measured as hanging is what is painted at no width.
          if (
            parts.some(
              ({ format }) => format !== "plain" && format !== "underlined",
            ) ||
            alignment === "justify"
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
