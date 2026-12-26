/**
 * A value painted in place of its template marker is one piece, however many
 * lines and spans it takes: a pointer resolves to one of the marker's ends, and
 * the caret before the value is at its first letter, the one after at its last.
 */

import { panic } from "better-result";
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fc from "fast-check";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { lineHoldsCaret } from "../internal/lineCaret";
import { applyTemplatePreviewToBlocks } from "../layout-bridge/convert/templatePreviewFlow";
import { findPositionInSpan } from "../layout-bridge/dom/clickToPositionDom";
import {
  descendantTextNodes,
  measurePaintedSpanRange,
} from "../layout-bridge/dom/textStreamDom";
import { clickToPositionInParagraph } from "../layout-bridge/engine/clickToPosition";
import { computeLinePmRange } from "../layout-bridge/engine/linePmRange";
import { installFixedWidthProvider } from "../layout-engine/measure/__tests__/fixedWidthProvider";
import {
  buildRunFontStyle,
  DEFAULT_FONT_FAMILY,
  DEFAULT_FONT_SIZE,
} from "../layout-engine/measure/measureHelpers";
import { measureTextWidth } from "../layout-engine/measure/measureProvider";
import type {
  MeasuredLine,
  ParagraphBlock,
  TextRun,
} from "../layout-engine/types";
import { renderLine } from "../layout-painter/renderParagraph";
import {
  findLineElementAtPosition,
  findPositionOnLineAtClientX,
  getCaretClientX,
} from "../prosemirror/utils/visualLineNavigation";

const CHAR = 7;
const LINE = 20;
// No spaces: those at a line's edge take no room, which is not in question here.
const BEFORE = "ab-";
const AFTER = "-cd";

let releaseDom = () => {};
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

const valueArb = fc.oneof(
  fc
    .string({ minLength: 1, maxLength: 40 })
    .filter((text) => !/\s/u.test(text)),
  fc.record({
    runs: fc.array(
      fc.record({
        text: fc.string({
          unit: fc.constantFrom("v", "W", "1"),
          minLength: 1,
          maxLength: 12,
        }),
        bold: fc.boolean(),
      }),
      { minLength: 1, maxLength: 4 },
    ),
  }),
);

/** The block's lines, each of at most `width` characters. */
const wrap = (block: ParagraphBlock, width: number): MeasuredLine[] => {
  const places = block.runs.flatMap((run, runIndex) =>
    run.kind === "text"
      ? Array.from(run.text, (_, char) => ({ runIndex, char }))
      : [],
  );
  return Array.from(
    { length: Math.ceil(places.length / width) },
    (_, index) => {
      const taken = places.slice(index * width, (index + 1) * width);
      const first = itemAt(taken, 0);
      const last = itemAt(taken, -1);
      return {
        fromRun: first.runIndex,
        fromChar: first.char,
        toRun: last.runIndex,
        toChar: last.char + 1,
        width: taken.length * CHAR,
        ascent: 12,
        descent: 3,
        lineHeight: LINE,
      };
    },
  );
};

const rectAt = (left: number, line: number, width: number) =>
  new DOMRect(left, line * LINE, width, LINE);

/** Paint the lines and give every letter a place on a grid. */
const paint = (block: ParagraphBlock, lines: readonly MeasuredLine[]) => {
  const container = document.createElement("div");
  const content = document.createElement("div");
  content.className = "layout-page-content";
  const paragraph = document.createElement("div");
  paragraph.className = "layout-paragraph";
  content.append(paragraph);
  container.append(content);
  document.body.append(container);
  const letters = new Map<Text, { line: number; column: number }>();
  const painted = lines.map((line, index) => {
    const element = renderLine(block, line, undefined, document, {
      availableWidth: 600,
      isLastLine: index === lines.length - 1,
      isFirstLine: index === 0,
      finalLineStretches: false,
      tabStops: [],
      leftIndentPx: 0,
      lineRightEdgePx: 600,
    });
    paragraph.append(element);
    let column = 0;
    for (const text of descendantTextNodes(element)) {
      letters.set(text, { line: index, column });
      column += text.length;
    }
    const spans = Array.from(
      element.querySelectorAll<HTMLElement>("span.layout-run-text"),
    );
    for (const span of spans) {
      const nodes = descendantTextNodes(span);
      const first = letters.get(itemAt(nodes, 0));
      const length = nodes.reduce((sum, node) => sum + node.length, 0);
      span.getBoundingClientRect = () =>
        rectAt((first?.column ?? 0) * CHAR, index, length * CHAR);
    }
    return { element, spans, columns: column };
  });
  const measure = document.createRange;
  document.createRange = () => {
    const range = measure.call(document);
    range.getBoundingClientRect = () => {
      const place =
        range.startContainer instanceof Text
          ? letters.get(range.startContainer)
          : undefined;
      return place === undefined
        ? rectAt(0, 0, 0)
        : rectAt((place.column + range.startOffset) * CHAR, place.line, 0);
    };
    return range;
  };
  return {
    container,
    painted,
    release: () => {
      document.createRange = measure;
      container.remove();
    },
  };
};

test(
  "a value over any number of lines stands for its marker's two ends",
  async () => {
    await assertProperty(
      fc.property(
        valueArb,
        fc.integer({ min: 5, max: 40 }),
        fc.integer({ min: 1, max: 25 }),
        (value, markerLength, width) => {
          const start = 1 + BEFORE.length;
          const end = start + markerLength;
          const marker = "m".repeat(markerLength);
          const source: ParagraphBlock = {
            kind: "paragraph",
            id: "p",
            pmStart: 0,
            pmEnd: end + AFTER.length + 1,
            runs: [
              {
                kind: "text",
                text: BEFORE + marker + AFTER,
                pmStart: 1,
                pmEnd: end + AFTER.length,
              },
            ],
          };
          const [block] = applyTemplatePreviewToBlocks([source], {
            entries: [{ from: start, to: end, value }],
            hidden: [],
            mode: "plain",
          });
          if (block?.kind !== "paragraph") panic("Expected the paragraph.");
          const isValue = (run: ParagraphBlock["runs"][number]) =>
            run.kind === "text" && run.templatePreview !== undefined;
          const lines = wrap(block, width);
          const ofValue = lines.flatMap((line, index) =>
            block.runs.slice(line.fromRun, line.toRun + 1).some(isValue)
              ? [index]
              : [],
          );
          const firstLine = itemAt(ofValue, 0);
          const lastLine = itemAt(ofValue, -1);
          const { container, painted, release } = paint(block, lines);
          try {
            const text = block.runs
              .filter((run): run is TextRun => run.kind === "text")
              .map((run) => run.text)
              .join("");
            const valueStart = BEFORE.length;
            const valueEnd = text.length - AFTER.length;
            for (const [
              index,
              { element, spans, columns },
            ] of painted.entries()) {
              for (let x = -3; x <= columns * CHAR + 3; x += 3) {
                const moved = findPositionOnLineAtClientX(element, x);
                expect(moved === null || moved <= start || moved >= end).toBe(
                  true,
                );
              }
              for (const span of spans) {
                if (!span.classList.contains("folio-template-preview-run"))
                  continue;
                const { left, right } = span.getBoundingClientRect();
                // However it is formatted, the line's part of the value counts.
                const from = Math.max(valueStart - index * width, 0) * CHAR;
                const to = Math.min(valueEnd - index * width, columns) * CHAR;
                for (let x = left; x <= right; x += 2) {
                  let expected = x - from < to - x ? start : end;
                  if (firstLine !== lastLine && index === firstLine)
                    expected = start;
                  if (firstLine !== lastLine && index === lastLine)
                    expected = end;
                  expect(findPositionInSpan(span, x, index * LINE + 5)).toBe(
                    expected,
                  );
                }
                // Selected or not, a piece of a value is so as a whole.
                expect(measurePaintedSpanRange(span, 1, start).type).toBe(
                  "outside",
                );
                expect(measurePaintedSpanRange(span, start, end).type).toBe(
                  "text",
                );
              }
              const line = lines[index] ?? panic("The line was measured.");
              const range = computeLinePmRange(block, line);
              for (const edge of [range.pmStart, range.pmEnd])
                expect(edge <= start || edge >= end).toBe(true);
              if (index < lastLine)
                expect(lineHoldsCaret(block, line, end)).toBe(false);
              if (index > firstLine)
                expect(lineHoldsCaret(block, line, start)).toBe(false);
            }
            expect(
              lines.some((line) => lineHoldsCaret(block, line, start)),
            ).toBe(true);
            expect(lines.some((line) => lineHoldsCaret(block, line, end))).toBe(
              true,
            );
            // The first place that shows a caret wins: at a line's end that is
            // the end of the line before.
            const shown = (offset: number) => {
              const line = Math.floor((offset - 1) / width);
              return { line, x: (offset - line * width) * CHAR };
            };
            for (const [position, offset] of [
              [start, valueStart],
              [end, valueEnd],
            ] as const) {
              const expected = shown(offset);
              expect(getCaretClientX(container, position)).toBe(expected.x);
              expect(findLineElementAtPosition(container, position)).toBe(
                painted[expected.line]?.element ?? null,
              );
            }
          } finally {
            release();
          }
        },
      ),
      { id: "wrapped-template-value-ends", numRuns: 200 },
    );
  },
  propertyTestTimeout(30_000),
);

test(
  "a click measured without the page lands at the nearer end of a formatted value",
  async () => {
    installFixedWidthProvider();
    await assertProperty(
      fc.property(
        valueArb,
        fc.integer({ min: 5, max: 40 }),
        fc.integer({ min: 1, max: 25 }),
        fc.double({ min: 0.01, max: 0.99, noNaN: true }),
        (value, markerLength, columns, share) => {
          const start = 1;
          const end = start + markerLength;
          const [block] = applyTemplatePreviewToBlocks(
            [
              {
                kind: "paragraph",
                id: "p",
                pmStart: 0,
                pmEnd: end + AFTER.length + 1,
                runs: [
                  {
                    kind: "text",
                    text: "m".repeat(markerLength) + AFTER,
                    pmStart: start,
                    pmEnd: end + AFTER.length,
                  },
                ],
              },
            ],
            {
              entries: [{ from: start, to: end, value }],
              hidden: [],
              mode: "plain",
            },
          );
          if (block?.kind !== "paragraph") panic("Expected the paragraph.");
          // At the very middle either end will do.
          fc.pre(Math.abs(share - 0.5) > 0.01);
          const lines = wrap(block, columns);
          const shown = lines.flatMap((line, index) => {
            let width = 0;
            let isLastInLine = false;
            for (const [at, run] of block.runs.entries()) {
              if (at < line.fromRun || at > line.toRun) continue;
              if (run.kind !== "text") continue;
              isLastInLine = run.templatePreview !== undefined;
              if (run.templatePreview === undefined) continue;
              width += measureTextWidth(
                run.text.slice(
                  at === line.fromRun ? line.fromChar : 0,
                  at === line.toRun ? line.toChar : undefined,
                ),
                buildRunFontStyle(run, DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE),
              );
            }
            return width === 0 ? [] : [{ index, width, isLastInLine }];
          });
          for (const [at, { index, width, isLastInLine }] of shown.entries()) {
            const places = [-5, 0, width * share];
            // Past the value is the text after it, where there is some.
            if (isLastInLine) places.push(width + 5);
            for (const x of places) {
              let expected = x * 2 < width ? start : end;
              if (shown.length > 1 && at === 0) expected = start;
              if (shown.length > 1 && at === shown.length - 1) expected = end;
              const click = clickToPositionInParagraph({
                fragment: {
                  kind: "paragraph",
                  blockId: block.id,
                  x: 0,
                  y: 0,
                  width: 10_000,
                  height: lines.length * LINE,
                  fromLine: 0,
                  toLine: lines.length,
                },
                block,
                measure: {
                  kind: "paragraph",
                  lines,
                  totalHeight: lines.length * LINE,
                },
                pageIndex: 0,
                localX: x,
                localY: index * LINE + 5,
              });
              expect(click?.pmPosition).toBe(expected);
            }
          }
        },
      ),
      { id: "formatted-template-value-click", numRuns: 200 },
    );
  },
  propertyTestTimeout(30_000),
);
