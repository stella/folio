import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { parseFieldInstruction } from "../docx/fieldParser";
import type { Page } from "../layout-engine/types";
import { bookmarkPageMap } from "./__tests__/bookmarkPageMap";
import { evaluateField } from "./evaluateField";
import { DEFAULT_FIELD_CLOCK } from "./fieldClock";
import type { FieldContext } from "./fieldContext";

const PROPERTY_RUNS = 100;
const FORMATS = [
  undefined,
  "decimal",
  "lowerRoman",
  "upperRoman",
  "lowerLetter",
  "upperLetter",
  "decimalZero",
] as const;
const SWITCHES = ["", "\\* MERGEFORMAT", "\\* Arabic", "\\* roman"] as const;

const pageArbitrary = fc.record({
  logicalNumber: fc.integer({ min: 1, max: 60 }),
  format: fc.constantFrom(...FORMATS),
});

const contextOn = (
  page: Page,
  bookmarkPages: FieldContext["bookmarkPages"],
): FieldContext => ({
  pageNumber: page.logicalNumber,
  ...(page.logicalNumberFormat === undefined
    ? {}
    : { pageNumberFormat: page.logicalNumberFormat }),
  totalPages: 9,
  bookmarkPages,
  bookmarkText: new Map(),
  seqValues: new Map(),
  clock: DEFAULT_FIELD_CLOCK,
});

test(
  "a page reference reads as PAGE does on the page it names",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(pageArbitrary, { minLength: 1, maxLength: 5 }),
        fc.constantFrom(...SWITCHES),
        async (numbers, picture) => {
          const pages = numbers.map(
            ({ logicalNumber, format }, index): Page => ({
              number: index + 1,
              logicalNumber,
              ...(format === undefined ? {} : { logicalNumberFormat: format }),
              fragments: [
                {
                  kind: "paragraph",
                  blockId: `p${index}`,
                  x: 0,
                  y: 0,
                  width: 1,
                  height: 1,
                  fromLine: 0,
                  toLine: 1,
                },
              ],
              margins: { top: 0, right: 0, bottom: 0, left: 0 },
              size: { w: 1, h: 1 },
            }),
          );
          const bookmarkPages = bookmarkPageMap(
            pages,
            pages.map((_page, index) => ({
              kind: "paragraph",
              id: `p${index}`,
              runs: [],
              bookmarks: [`_Ref${index}`],
            })),
          );
          for (const from of pages)
            for (const [index, target] of pages.entries())
              expect(
                evaluateField(
                  parseFieldInstruction(`PAGEREF _Ref${index} ${picture} \\h`),
                  contextOn(from, bookmarkPages),
                ),
              ).toBe(
                evaluateField(
                  parseFieldInstruction(`PAGE ${picture}`),
                  contextOn(target, bookmarkPages),
                ),
              );
        },
      ),
      {
        id: "a page reference reads as PAGE does on the page it names",
        numRuns: PROPERTY_RUNS,
      },
    );
  },
  propertyTestTimeout(5000),
);
