import { afterEach, beforeEach, describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { ParagraphBlock } from "../types";
import { findClearBreakY } from "./floatingLineClearance";
import type { FloatingImageZone } from "./floatingZones";
import { resetCanvasContext } from "./measureContainer";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

const originalDocument = globalThis.document;

beforeEach(() => {
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: {
      createElement(tagName: string) {
        if (tagName !== "canvas") {
          return {};
        }
        return {
          getContext() {
            return {
              font: "",
              measureText(text: string) {
                return { width: text.length * 7 };
              },
            };
          },
        };
      },
    },
  });
  resetCanvasContext();
});

afterEach(() => {
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: originalDocument,
  });
  resetCanvasContext();
});

const makePara = (runs: ParagraphBlock["runs"]): ParagraphBlock => ({
  kind: "paragraph",
  id: "p-clear",
  runs,
});

describe("text-wrapping line break clear (left, right, all)", () => {
  const leftFloat: FloatingImageZone = {
    leftMargin: 150,
    rightMargin: 0,
    topY: 0,
    bottomY: 120,
  };
  const rightFloat: FloatingImageZone = {
    leftMargin: 0,
    rightMargin: 150,
    topY: 0,
    bottomY: 180,
  };
  const floatingTable: FloatingImageZone = {
    source: "floatingTable",
    leftMargin: 200,
    rightMargin: 0,
    topY: 0,
    bottomY: 140,
  };

  test("clear='left' moves the following line below left floats only", () => {
    const block = makePara([
      { kind: "text", text: "Before" },
      { kind: "lineBreak", clear: "left" },
      { kind: "text", text: "After" },
    ]);
    const measure = measureParagraph(block, 400, {
      fieldValues: NO_FIELD_VALUES,
      floatingZones: [leftFloat, rightFloat],
      paragraphYOffset: 0,
    });
    expect(measure.lines.length).toBe(2);
    const line1Top =
      measure.lines[0]!.lineHeight + (measure.lines[1]!.floatSkipBefore ?? 0);
    expect(line1Top).toBeGreaterThanOrEqual(leftFloat.bottomY);
    expect(line1Top).toBeLessThan(rightFloat.bottomY);
    expect(measure.lines[1]!.leftOffset ?? 0).toBe(0);
    expect(measure.lines[1]!.rightOffset).toBe(rightFloat.rightMargin);
  });

  test("clear='right' moves the following line below right floats", () => {
    const block = makePara([
      { kind: "text", text: "Before" },
      { kind: "lineBreak", clear: "right" },
      { kind: "text", text: "After" },
    ]);
    const measure = measureParagraph(block, 400, {
      fieldValues: NO_FIELD_VALUES,
      floatingZones: [leftFloat, rightFloat],
      paragraphYOffset: 0,
    });
    expect(measure.lines.length).toBe(2);
    const line1Top =
      measure.lines[0]!.lineHeight + (measure.lines[1]!.floatSkipBefore ?? 0);
    expect(line1Top).toBeGreaterThanOrEqual(rightFloat.bottomY);
    expect(measure.lines[1]!.rightOffset ?? 0).toBe(0);
  });

  test("clear='all' moves below floating tables and all side floats", () => {
    const block = makePara([
      { kind: "lineBreak", clear: "all" },
      { kind: "text", text: "Heading after floating table" },
    ]);
    const measure = measureParagraph(block, 400, {
      fieldValues: NO_FIELD_VALUES,
      floatingZones: [floatingTable],
      paragraphYOffset: 0,
    });
    expect(measure.lines.length).toBe(2);
    const line1Top =
      measure.lines[0]!.lineHeight + (measure.lines[1]!.floatSkipBefore ?? 0);
    expect(line1Top).toBeGreaterThanOrEqual(floatingTable.bottomY);
    expect(measure.lines[1]!.leftOffset ?? 0).toBe(0);
  });

  test(
    "findClearBreakY never overlaps any matching float on the cleared side(s) and is monotonic",
    async () => {
      const zoneArb = fc
        .record({
          side: fc.constantFrom(
            "left" as const,
            "right" as const,
            "both" as const,
          ),
          topY: fc.integer({ min: 0, max: 300 }),
          height: fc.integer({ min: 10, max: 150 }),
          isTable: fc.boolean(),
        })
        .map(({ side, topY, height, isTable }): FloatingImageZone => {
          const zone: FloatingImageZone = {
            leftMargin: side === "left" ? 120 : 0,
            rightMargin: side === "right" ? 120 : 0,
            topY,
            bottomY: topY + height,
          };
          if (isTable) {
            zone.source = "floatingTable";
          }
          if (side === "both") {
            zone.fullWidthBlock = true;
          }
          return zone;
        });

      await fc.assert(
        fc.property(
          fc.integer({ min: 0, max: 300 }),
          fc.integer({ min: 10, max: 30 }),
          fc.array(zoneArb, { minLength: 0, maxLength: 8 }),
          fc.constantFrom(
            "none" as const,
            "left" as const,
            "right" as const,
            "all" as const,
          ),
          (startY, lineHeight, zones, clear) => {
            const y = findClearBreakY(startY, lineHeight, zones, clear);
            expect(y).toBeGreaterThanOrEqual(startY);
            if (clear === "none") {
              expect(y).toBe(startY);
              return;
            }
            for (const zone of zones) {
              const overlaps = y + lineHeight > zone.topY && y < zone.bottomY;
              if (!overlaps) continue;
              let matchesSide = false;
              if (clear === "all") {
                matchesSide =
                  zone.leftMargin > 0 ||
                  zone.rightMargin > 0 ||
                  zone.fullWidthBlock === true;
              } else if (clear === "left") {
                matchesSide =
                  zone.leftMargin > 0 || zone.fullWidthBlock === true;
              } else {
                matchesSide =
                  zone.rightMargin > 0 || zone.fullWidthBlock === true;
              }
              expect(matchesSide).toBe(false);
            }
          },
        ),
        propertyConfig(),
      );
    },
    propertyTestTimeout(15_000),
  );
});
