/**
 * A field on several lines is one piece of the document: its lines show its
 * result once, a pointer resolves to one of its ends, the caret before it
 * stands on its first line and the one after it on its last.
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
import { EditorState } from "prosemirror-state";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { lineHoldsCaret } from "../internal/lineCaret";
import { spanEdges } from "../internal/paintedSpan";
import { remapMarkupViewBlocks } from "../layout-bridge/convert/markupViewFlow";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { findPositionInSpan } from "../layout-bridge/dom/clickToPositionDom";
import { measurePaintedSpanRange } from "../layout-bridge/dom/textStreamDom";
import {
  clickToPositionInParagraph,
  positionToX,
} from "../layout-bridge/engine/clickToPosition";
import {
  getCaretPosition,
  selectionToRects,
} from "../layout-bridge/engine/selectionRects";
import { layoutDocument } from "../layout-engine";
import { installFixedWidthProvider } from "../layout-engine/measure/__tests__/fixedWidthProvider";
import { preloadHyphenationDictionaries } from "../layout-engine/measure/hyphenationPreload";
import {
  measuredFieldValues,
  measureParagraph,
  NO_FIELD_VALUES,
} from "../layout-engine/measure/measureParagraph";
import {
  fragmentMeasureSignature,
  measureSignature,
} from "../layout-engine/measure/measureSignature";
import { findPageIndexContainingPmPos } from "../layout-engine/pmPageIndex";
import type {
  FieldRun,
  FieldTextValues,
  FlowBlock,
  MeasuredLine,
  ParagraphBlock,
  ParagraphMeasure,
  Run,
} from "../layout-engine/types";
import { getPageTextFromLayout } from "../paged-layout/pageText";
import { projectMarkupView } from "../prosemirror/markupViewProjection";
import { schema } from "../prosemirror/schema";
import {
  findLineElementAtPosition,
  findPositionOnLineAtClientX,
} from "../prosemirror/utils/visualLineNavigation";
import { CHAR, LINE, paintLineGrid } from "./paintLineGrid";

let releaseDom = () => {};
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());
beforeEach(() => installFixedWidthProvider());

const BEFORE = "ab ";
const AFTER = " cd";
const START = 1 + BEFORE.length;
const END = START + 1;
const FIELD_INDEX = 1;
const PARAGRAPH_END = END + AFTER.length + 1;

const fieldParagraph = (
  result: string,
  field: Partial<FieldRun> = {},
): ParagraphBlock => ({
  kind: "paragraph",
  id: "p",
  pmStart: 0,
  pmEnd: PARAGRAPH_END,
  runs: [
    { kind: "text", text: BEFORE, pmStart: 1, pmEnd: START },
    {
      kind: "field",
      fieldType: "OTHER",
      instruction: "REF Target",
      fallback: result,
      pmStart: START,
      pmEnd: END,
      ...field,
    },
    { kind: "text", text: AFTER, pmStart: END, pmEnd: END + AFTER.length },
  ],
});

const measured = (
  block: ParagraphBlock,
  width: number,
  fieldValues: FieldTextValues = NO_FIELD_VALUES,
): ParagraphMeasure => measureParagraph(block, width, { fieldValues });

/** The lines that show the field. */
const fieldLines = ({ lines }: ParagraphMeasure): number[] =>
  lines.flatMap((line, index) => (line.fieldText ? [index] : []));

const words = fc
  .array(
    fc.string({
      unit: fc.constantFrom("v", "W", "1"),
      minLength: 1,
      maxLength: 9,
    }),
    { minLength: 1, maxLength: 12 },
  )
  .map((parts) => parts.join(" "));
const widths = fc.integer({ min: 40, max: 400 });

test(
  "its lines show its result once and stand for its two ends",
  async () => {
    await assertProperty(
      fc.property(words, widths, (result, width) => {
        const block = fieldParagraph(result);
        const measure = measured(block, width);
        const { lines } = measure;
        const shown = fieldLines(measure);
        const first = itemAt(shown, 0);
        const last = itemAt(shown, -1);
        expect(measuredFieldValues(block, measure).get(START)).toEqual({
          type: "fixed",
          text: result,
        });
        const startLine = lines.findIndex((line) =>
          lineHoldsCaret(block, line, START),
        );
        expect(startLine).toBeGreaterThanOrEqual(0);
        expect(startLine).toBeLessThanOrEqual(first);
        for (const [index, line] of lines.entries()) {
          if (index > first)
            expect(lineHoldsCaret(block, line, START)).toBe(false);
          if (index < last)
            expect(lineHoldsCaret(block, line, END)).toBe(false);
        }
        expect(lines.some((line) => lineHoldsCaret(block, line, END))).toBe(
          true,
        );

        const { container, painted, release } = paintLineGrid(block, lines);
        try {
          for (const index of shown) {
            const { element, spans } = itemAt(painted, index);
            const span =
              spans.find(({ dataset }) => dataset["pmStart"] === `${START}`) ??
              panic("The line paints its piece of the field.");
            const { left, right } = span.getBoundingClientRect();
            const wraps = first !== last;
            for (let x = left; x <= right; x += CHAR / 2) {
              const position = findPositionInSpan(span, x, index * LINE + 5);
              expect([START, END]).toContain(position ?? -1);
              if (wraps && index === first) expect(position).toBe(START);
              if (wraps && index === last) expect(position).toBe(END);
              expect([START, END]).toContain(
                findPositionOnLineAtClientX(element, x) ?? -1,
              );
            }
            // Selected or not, each piece is so as a whole.
            expect(measurePaintedSpanRange(span, START, END).type).toBe("text");
            expect(measurePaintedSpanRange(span, 1, START).type).toBe(
              "outside",
            );
            // Home and End keep to the ends this line shows.
            let ends: ReturnType<typeof spanEdges> = {
              start: START,
              end: END,
            };
            if (wraps && index === first) ends = { start: START, end: START };
            else if (wraps && index === last) ends = { start: END, end: END };
            else if (wraps) ends = undefined;
            expect(spanEdges(span)).toEqual(ends);
          }
          expect(findLineElementAtPosition(container, END)).toBe(
            itemAt(painted, last).element,
          );
        } finally {
          release();
        }
      }),
      { id: "wrapped-field-result-ends", numRuns: 100 },
    );
  },
  propertyTestTimeout(30_000),
);

test(
  "a measure made from another one's fields is the one made fresh",
  async () => {
    await assertProperty(
      fc.property(words, words, widths, widths, (cached, value, from, to) => {
        const block = fieldParagraph(cached);
        const values: FieldTextValues = new Map([
          [START, { type: "fixed", text: value }],
        ]);
        const again = measured(
          block,
          to,
          measuredFieldValues(block, measured(block, from, values)),
        );
        expect(again).toEqual(measured(block, to, values));
      }),
      { id: "wrapped-field-result-remeasure" },
    );
  },
  propertyTestTimeout(30_000),
);

type ClickOptions = {
  block: ParagraphBlock;
  measure: ParagraphMeasure;
  width: number;
  lineIndex: number;
  x: number;
};

const clickIn = ({ block, measure, width, lineIndex, x }: ClickOptions) =>
  clickToPositionInParagraph({
    fragment: {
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
    pageIndex: 0,
    localX: x,
    localY: lineIndex * itemAt(measure.lines, 0).lineHeight + 1,
  })?.pmPosition;

describe("a field result on three lines", () => {
  const RESULT = "vvvv wwww 1111";
  // 11 pt glyphs of the fixed provider are 7.33 px wide: six to a line.
  const WIDTH = 46;
  const LAST_PIECE_LINE = 3;

  const laidOut = (pageHeight: number) => {
    const block = fieldParagraph(RESULT);
    const measure = measured(block, WIDTH);
    const layout = layoutDocument([block], [measure], {
      pageSize: { w: WIDTH, h: pageHeight },
      margins: { top: 0, right: 0, bottom: 0, left: 0 },
    });
    return { block, measure, layout };
  };

  test("shows one word on each line", () => {
    const { measure } = laidOut(1000);
    expect(
      measure.lines.map((line) => line.fieldText?.get(FIELD_INDEX)),
    ).toEqual([
      undefined,
      { type: "fixed", text: "vvvv ", piece: { from: 0, shownEnd: "start" } },
      { type: "fixed", text: "wwww ", piece: { from: 5, shownEnd: "none" } },
      { type: "fixed", text: "1111", piece: { from: 10, shownEnd: "end" } },
      undefined,
    ]);
  });

  test("is selected and shows its carets on the lines that hold it", () => {
    const { block, measure, layout } = laidOut(1000);
    const height = itemAt(measure.lines, 0).lineHeight;
    const rects = selectionToRects(layout, [block], [measure], START, END);
    expect(rects.map(({ y }) => Math.round(y / height))).toEqual([1, 2, 3]);
    for (const { width } of rects) expect(width).toBeGreaterThan(4 * CHAR);
    const caretLine = (position: number) => {
      const found = getCaretPosition(layout, [block], [measure], position);
      return found.type === "shown"
        ? { line: Math.round(found.caret.y / height), x: found.caret.x }
        : undefined;
    };
    expect(caretLine(END)?.line).toBe(LAST_PIECE_LINE);
    expect(caretLine(END)?.x).toBeGreaterThan(4 * CHAR);
  });

  test("resolves a click to the end its piece shows", () => {
    const { block, measure } = laidOut(1000);
    const clickOn = (lineIndex: number, x: number) =>
      clickIn({ block, measure, width: WIDTH, lineIndex, x });
    expect(clickOn(1, 20)).toBe(START);
    expect(clickOn(LAST_PIECE_LINE, 5)).toBe(END);
  });

  test("resolves a click beside its piece to the end its piece shows", () => {
    const { block, measure } = laidOut(1000);
    const clickOn = (lineIndex: number, x: number) =>
      clickIn({ block, measure, width: WIDTH, lineIndex, x });
    expect([clickOn(1, -5), clickOn(1, WIDTH + 20)]).toEqual([START, START]);
    // The space after the field hangs on its last line.
    expect([
      clickOn(LAST_PIECE_LINE, -5),
      clickOn(LAST_PIECE_LINE, WIDTH + 20),
    ]).toEqual([END, END + 1]);
  });

  test("keeps to its two ends when its content takes several positions", () => {
    const end = START + 6;
    const { runs, ...paragraph } = fieldParagraph(RESULT, { pmEnd: end });
    const block: ParagraphBlock = {
      ...paragraph,
      pmEnd: end + AFTER.length + 1,
      runs: [
        ...runs.slice(0, -1),
        {
          kind: "text",
          text: AFTER,
          pmStart: end,
          pmEnd: end + AFTER.length,
        },
      ],
    };
    const measure = measured(block, WIDTH);
    const layout = layoutDocument([block], [measure], {
      pageSize: { w: WIDTH, h: 1000 },
      margins: { top: 0, right: 0, bottom: 0, left: 0 },
    });
    const clicked = [1, 2, LAST_PIECE_LINE].flatMap((lineIndex) =>
      [-5, 2, 20, WIDTH - 15].map((x) =>
        clickIn({ block, measure, width: WIDTH, lineIndex, x }),
      ),
    );
    expect(clicked.slice(0, 4)).toEqual([START, START, START, START]);
    for (const position of clicked.slice(4, 8)) {
      expect([START, end]).toContain(position ?? -1);
    }
    expect(clicked.slice(8)).toEqual([end, end, end, end]);
    const caret = getCaretPosition(layout, [block], [measure], end);
    const { lineHeight } = itemAt(measure.lines, 0);
    if (caret.type !== "shown") panic("The caret after the field shows.");
    expect(Math.round(caret.caret.y / lineHeight)).toBe(LAST_PIECE_LINE);
    expect(caret.caret.x).toBeGreaterThan(4 * CHAR);
    // The place after it is the end of its last piece, not in the text beside.
    const atEnd = positionToX(block, measure, end, WIDTH);
    expect(atEnd?.lineIndex).toBe(LAST_PIECE_LINE);
    expect(atEnd?.x).toBeCloseTo(caret.caret.x, 3);
  });

  test("keeps the text after a field of several positions in its place", () => {
    const end = 8;
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p",
      pmStart: 0,
      pmEnd: end + 4,
      runs: [
        {
          kind: "field",
          fieldType: "OTHER",
          fallback: "c",
          pmStart: 1,
          pmEnd: end,
        },
        { kind: "text", text: " cd", pmStart: end, pmEnd: end + 3 },
      ],
    };
    const measure = measured(block, 400);
    const glyph = itemAt(measure.lines, 0).width / 4;
    for (const [position, glyphs] of [
      [1, 0],
      [end, 1],
      [end + 1, 2],
      [end + 3, 4],
    ] as const) {
      expect(positionToX(block, measure, position, 400)?.x).toBeCloseTo(
        glyphs * glyph,
        3,
      );
    }
  });

  test("splits across pages, its first end on one and its last on the other", () => {
    const { measure } = laidOut(1000);
    const height = itemAt(measure.lines, 0).lineHeight;
    const { layout } = laidOut(height * 3.5);
    expect(layout.pages).toHaveLength(2);
    expect(findPageIndexContainingPmPos(layout, START)).toBe(0);
    expect(findPageIndexContainingPmPos(layout, END)).toBe(1);
  });

  test("is signed by the end a line shows", () => {
    // Both values fill the second line alike; only one of them ends there.
    const signatures = ["vvvvvvwwwwww", "vvvvvvwwwwwwv"].map((text) => {
      const block = fieldParagraph(text);
      const measure = measured(
        { ...block, runs: block.runs.slice(1, 2) },
        WIDTH,
      );
      return fragmentMeasureSignature(
        {
          kind: "paragraph",
          blockId: block.id,
          x: 0,
          y: 0,
          width: WIDTH,
          height: 0,
          fromLine: 1,
          toLine: 2,
        },
        measure,
      );
    });
    expect(signatures[0]).not.toBe(itemAt(signatures, 1));
  });

  test("is signed by the text of each line", () => {
    const block = fieldParagraph(RESULT);
    const signatures = ["vvvv wwww 1111", "vvvv wwww 1112"].map((text) =>
      measureSignature(
        measured(block, WIDTH, new Map([[START, { type: "fixed", text }]])),
      ),
    );
    expect(signatures[0]).not.toBe(itemAt(signatures, 1));
  });
});

test("a tab left alone by a small result that moves down keeps the height text leaves it", () => {
  const RESULT = "vvvvvvvvvvvv";
  const shared = { fontSize: 8 };
  const heights = (run: Run) =>
    measured(
      { kind: "paragraph", id: "p", runs: [{ kind: "tab" }, run] },
      90,
    ).lines.map(({ lineHeight }) => lineHeight);
  expect(
    heights({ ...shared, kind: "field", fieldType: "OTHER", fallback: RESULT }),
  ).toEqual(heights({ ...shared, kind: "text", text: RESULT }));
});

describe("the spaces a line ends with", () => {
  const WIDTH = 60;
  const comment: Partial<FieldRun> = { commentIds: [3] };
  const link: Partial<FieldRun> = { hyperlink: { href: "#Target" } };
  const insertion: Partial<FieldRun> = { isInsertion: true };
  test.each([
    ["hang after a field before more spaces", "foo ", " barbar", {}, "foo"],
    ["hang after a field that ends the line", "foo ", "barbar", {}, "foo"],
    ["show in an inserted field", "foo ", "barbar", insertion, "foo "],
    ["show in a linked field", "foo ", "barbar", link, "foo "],
    ["show in a commented field", "foo ", "barbar", comment, "foo "],
  ])("%s", (_name, result, after, field, shown) => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: "p",
      runs: [
        {
          kind: "field",
          fieldType: "OTHER",
          fallback: result,
          pmStart: 1,
          pmEnd: 2,
          ...field,
        },
        {
          kind: "text",
          text: after,
          pmStart: 2,
          pmEnd: 2 + after.length,
        },
      ],
    };
    const { lines } = measured(block, WIDTH);
    expect(lines).toHaveLength(2);
    const { painted, release } = paintLineGrid(block, lines);
    try {
      const span = itemAt(painted, 0).spans.find(
        ({ dataset }) => dataset["pmStart"] === "1",
      );
      expect(span?.textContent).toBe(shown);
    } finally {
      release();
    }
  });
});

test("a word in a field is hyphenated where text is", async () => {
  expect((await preloadHyphenationDictionaries(["en-US"])).isOk()).toBe(true);
  const attrs: ParagraphBlock["attrs"] = {
    automaticHyphenation: { enabled: true },
  };
  const word = "hyphenation";
  const language = { val: "en-US" };
  for (let width = 40; width < 120; width += 4) {
    const field = measured(
      {
        kind: "paragraph",
        id: "p",
        attrs,
        runs: [{ kind: "field", fieldType: "OTHER", fallback: word, language }],
      },
      width,
    ).lines;
    const text = measured(
      {
        kind: "paragraph",
        id: "p",
        attrs,
        runs: [{ kind: "text", text: word, language }],
      },
      width,
    ).lines;
    const shape = ({
      width: lineWidth,
      lineHeight,
      discretionaryHyphen,
    }: MeasuredLine) => ({ lineWidth, lineHeight, discretionaryHyphen });
    expect(field.map(shape)).toEqual(text.map(shape));
    if (width === 60) {
      expect(text.some((line) => line.discretionaryHyphen !== undefined)).toBe(
        true,
      );
    }
  }
});

test("a hyphen at the end of a field leaves nothing of it for the next line", async () => {
  expect((await preloadHyphenationDictionaries(["en-US"])).isOk()).toBe(true);
  const { attrs, runs } = {
    attrs: { automaticHyphenation: { enabled: true } },
    runs: [
      { kind: "text", text: "ab " },
      {
        kind: "field",
        fieldType: "OTHER",
        fallback: "hyphen",
        language: { val: "en-US" },
      },
      { kind: "text", text: "ation", language: { val: "en-US" } },
    ],
  } satisfies Pick<ParagraphBlock, "attrs" | "runs">;
  const { lines } = measured({ kind: "paragraph", id: "p", attrs, runs }, 76);
  expect(lines[0]?.discretionaryHyphen).toEqual({ runIndex: 1 });
  expect(lines.map(({ fromRun, fromChar }) => [fromRun, fromChar])).toEqual([
    [0, 0],
    [2, 0],
  ]);
  expect(lines[1]?.fieldText).toBeUndefined();
});

test(
  "the pages of a document hold the text each view shows of it once",
  async () => {
    const paragraphOf = fc.array(
      fc.record({
        text: words,
        isField: fc.boolean(),
        isDeleted: fc.boolean(),
      }),
      { minLength: 1, maxLength: 4 },
    );
    const deletion = (
      schema.marks["deletion"] ?? panic("The schema marks deletions.")
    ).create({ revisionId: 1 });
    await assertProperty(
      fc.property(
        fc.array(paragraphOf, { minLength: 1, maxLength: 4 }),
        widths,
        fc.integer({ min: 2, max: 6 }),
        (paragraphs, width, linesPerPage) => {
          const doc = schema.node(
            "doc",
            null,
            paragraphs.map((parts) =>
              schema.node(
                "paragraph",
                null,
                parts.map(({ text, isField, isDeleted }) => {
                  const marks = isDeleted ? [deletion] : [];
                  return isField
                    ? schema.node(
                        "field",
                        {
                          fieldType: "REF",
                          instruction: "REF Target",
                          displayText: text,
                        },
                        undefined,
                        marks,
                      )
                    : schema.text(text, marks);
                }),
              ),
            ),
          );
          const layoutOf = (blocks: FlowBlock[]) => {
            const measures = blocks.map((block) =>
              block.kind === "paragraph"
                ? measured(block, width)
                : panic("The document holds paragraphs only."),
            );
            const height = itemAt(itemAt(measures, 0).lines, 0).lineHeight;
            return layoutDocument(blocks, measures, {
              pageSize: { w: width, h: height * linesPerPage + 1 },
              margins: { top: 0, right: 0, bottom: 0, left: 0 },
            });
          };
          const authored = layoutOf(toFlowBlocks(doc, {}));
          const state = EditorState.create({ doc });
          const parts = paragraphs.flat();
          for (const [mode, shown] of [
            ["all-markup", parts],
            ["original", parts],
            ["no-markup", parts.filter(({ isDeleted }) => !isDeleted)],
          ] as const) {
            const projection = projectMarkupView(state, mode);
            // The pages are the view's own, or still those of the last one.
            const layouts =
              projection.type === "resolved"
                ? [
                    authored,
                    layoutOf(
                      remapMarkupViewBlocks(
                        toFlowBlocks(projection.doc, {}),
                        projection,
                      ),
                    ),
                  ]
                : [authored];
            for (const layout of layouts) {
              const pages = layout.pages.map(
                (_page, index) =>
                  getPageTextFromLayout({
                    layout,
                    doc,
                    page: index + 1,
                    projection,
                  }) ?? "",
              );
              expect(pages.join("").replaceAll("\n", "")).toBe(
                shown.map(({ text }) => text).join(""),
              );
            }
          }
        },
      ),
      { id: "wrapped-field-result-page-text" },
    );
  },
  propertyTestTimeout(30_000),
);

describe("one box, as before", () => {
  const boxes: [string, ParagraphBlock, FieldTextValues][] = [
    [
      "a text that depends on the page",
      fieldParagraph("cached"),
      new Map([[START, { type: "perPage", measureText: "vvvv wwww 1111" }]]),
    ],
    [
      "a checkbox",
      fieldParagraph("vvvv wwww", { resultShape: "checkbox" }),
      NO_FIELD_VALUES,
    ],
  ];
  test.each(boxes)("%s stays on one line", (_name, block, values) => {
    const measure = measured(block, 46, values);
    expect(fieldLines(measure)).toHaveLength(1);
    const line = measure.lines.find(({ fieldText }) => fieldText);
    expect(line?.fieldText?.get(FIELD_INDEX)).toEqual(
      values.get(START) ?? { type: "fixed", text: "vvvv wwww" },
    );
  });

  test("a blank result alone in its paragraph keeps its line", () => {
    const [, field] = fieldParagraph("   ").runs;
    if (field === undefined) panic("The paragraph has its field.");
    const { lines } = measured(
      { kind: "paragraph", id: "blank", runs: [field] },
      46,
    );
    expect(lines).toHaveLength(1);
    expect(lines[0]?.fieldText?.get(0)).toEqual({ type: "fixed", text: "   " });
  });
});
