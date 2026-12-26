import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { ParagraphBlock } from "../types";
import {
  collectCrossRunWord,
  computeFollowingTextLeads,
  computeProtectedCrossRunGlueWidths,
  computeTrailingGlueWidths,
} from "./crossRunWords";
import { MAX_HYPHENATION_WORD_LENGTH } from "./lineBreakProvider";
import { NO_FIELD_VALUES } from "./measureParagraph";
import { getMeasureProvider, setMeasureProvider } from "./measureProvider";

const paragraph = (texts: string[]): ParagraphBlock => ({
  kind: "paragraph",
  id: "00000001",
  runs: texts.map((text) => ({ kind: "text", text })),
});

test("a lone run shares immutable boundary results regardless of its text", () => {
  const empty = paragraph([]);
  expect(computeTrailingGlueWidths(empty, NO_FIELD_VALUES, [])).toEqual([]);
  expect(computeProtectedCrossRunGlueWidths(empty)).toEqual([]);
  expect(computeFollowingTextLeads(empty, NO_FIELD_VALUES)).toEqual([]);

  const single = paragraph([""]);
  const widths = computeTrailingGlueWidths(single, NO_FIELD_VALUES, [[]]);
  const leads = computeFollowingTextLeads(single, NO_FIELD_VALUES);
  expect(widths).toEqual([0]);
  expect(leads).toEqual([undefined]);
  expect(Object.isFrozen(widths)).toBe(true);
  expect(Object.isFrozen(leads)).toBe(true);
  for (const text of ["A", "𝔸", "v ", "a\u00a0 b"]) {
    const block = paragraph([text]);
    expect(computeTrailingGlueWidths(block, NO_FIELD_VALUES, [[]])).toBe(
      widths,
    );
    expect(computeProtectedCrossRunGlueWidths(block)).toBe(widths);
    expect(computeFollowingTextLeads(block, NO_FIELD_VALUES)).toBe(leads);
  }
});

test(
  "following-run leads retain complete supplementary characters",
  async () => {
    await assertProperty(
      fc.property(fc.integer({ min: 0x10000, max: 0x10ffff }), (point) => {
        const character = String.fromCodePoint(point);
        expect(
          computeFollowingTextLeads(
            paragraph(["a", "", `${character}tail`]),
            NO_FIELD_VALUES,
          ),
        ).toEqual([character, character, undefined]);
      }),
      {
        numRuns: 100,
        id: "following run leads retain complete Unicode characters",
      },
    );
  },
  propertyTestTimeout(10_000),
);

test(
  "complete-scalar lookahead retains the cross-run word budget",
  async () => {
    setMeasureProvider({
      ...getMeasureProvider(),
      measureTextWidth: (text) => text.length,
    });
    await assertProperty(
      fc.property(fc.integer({ min: 0x1d400, max: 0x1d419 }), (point) => {
        const character = String.fromCodePoint(point);
        const prefix = "a".repeat(MAX_HYPHENATION_WORD_LENGTH);
        const block = paragraph([
          prefix.slice(0, 1),
          `${prefix.slice(1)}${character}tail`,
        ]);
        expect(
          collectCrossRunWord({ block, startRunIndex: 0, startChar: 0 }),
        ).toBeUndefined();
      }),
      {
        numRuns: 30,
        id: "Unicode lookahead preserves cross-run word limits",
      },
    );
  },
  propertyTestTimeout(10_000),
);
