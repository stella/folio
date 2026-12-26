/**
 * Text beside floating tables keeps clear of every table that reaches it, also
 * when another table or picture is anchored in the text beside the first.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { resolveEffectiveParagraphSpacingTree } from "../paragraphSpacing";
import type { FlowBlock, ParagraphBlock, TableBlock } from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureBlocks } from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";

const CONTENT_WIDTH = 600;
const PAGE = {
  pageWidth: 800,
  pageHeight: 4000,
  marginLeft: 100,
  marginRight: 100,
  marginBottom: 40,
  contentLeft: 100,
  columnIndex: 0,
  columnCount: 1,
};

/** A line is broken at an estimated height, a few pixels under its own here. */
const ESTIMATE_SLACK = 4;

type Side = "left" | "right";
type Item =
  | { type: "text"; words: number }
  | { type: "picture"; words: number; height: number }
  | {
      type: "table";
      side: Side;
      width: number;
      height: number;
      offset: number;
    };

const words = fc.integer({ min: 1, max: 60 });
const item: fc.Arbitrary<Item> = fc.oneof(
  { weight: 3, arbitrary: fc.record({ type: fc.constant("text"), words }) },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("picture"),
      words,
      height: fc.integer({ min: 10, max: 120 }),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      type: fc.constant("table"),
      side: fc.constantFrom("left", "right"),
      width: fc.integer({ min: 40, max: 200 }),
      height: fc.integer({ min: 20, max: 300 }),
      offset: fc.integer({ min: 0, max: 60 }),
    }),
  },
);

const paragraph = (id: string, count: number): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text: "word ".repeat(count) }],
});

const blockOf = (entry: Item, index: number): FlowBlock => {
  const id = `block-${index}`;
  switch (entry.type) {
    case "text":
      return paragraph(id, entry.words);
    case "picture": {
      const block = paragraph(id, entry.words);
      block.runs.unshift({
        kind: "image",
        src: "data:image/png;base64,",
        width: 100,
        height: entry.height,
        wrapType: "square",
        displayMode: "float",
        cssFloat: "right",
      });
      return block;
    }
    case "table":
      return {
        kind: "table",
        id,
        columnWidths: [entry.width],
        floating: {
          horzAnchor: "margin",
          vertAnchor: "text",
          tblpXSpec: entry.side,
          tblpY: entry.offset,
        },
        rows: [
          {
            id: `${id}-row`,
            height: entry.height,
            heightRule: "exact",
            cells: [{ id: `${id}-cell`, blocks: [paragraph(`${id}-text`, 1)] }],
          },
        ],
      } satisfies TableBlock;
    default:
      return entry satisfies never;
  }
};

test(
  "text keeps clear of every floating table that reaches it",
  async () => {
    await assertProperty(
      fc.property(fc.array(item, { minLength: 2, maxLength: 9 }), (items) => {
        withFakeTextMeasure(
          () => {
            const measures = measureBlocks(
              resolveEffectiveParagraphSpacingTree(items.map(blockOf)),
              CONTENT_WIDTH,
              NO_FIELD_VALUES,
              0,
              PAGE,
            );
            const tables: {
              side: Side;
              width: number;
              top: number;
              bottom: number;
            }[] = [];
            let cursor = 0;
            for (const [index, entry] of items.entries()) {
              const measure = measures[index];
              if (entry.type === "table") {
                if (measure?.kind !== "table")
                  throw new Error("Expected a table");
                tables.push({
                  side: entry.side,
                  width: measure.totalWidth,
                  top: cursor + entry.offset,
                  bottom: cursor + entry.offset + measure.totalHeight,
                });
                continue;
              }
              if (measure?.kind !== "paragraph")
                throw new Error("Expected a paragraph");
              let top = cursor;
              for (const line of measure.lines) {
                top += line.floatSkipBefore ?? 0;
                const bottom = top + line.lineHeight;
                for (const table of tables) {
                  if (
                    bottom <= table.top + ESTIMATE_SLACK ||
                    top >= table.bottom - 1
                  )
                    continue;
                  const room =
                    table.side === "left" ? line.leftOffset : line.rightOffset;
                  expect(room ?? 0).toBeGreaterThanOrEqual(table.width);
                }
                top = bottom;
              }
              cursor += measure.totalHeight;
            }
          },
          { charWidth: fixedCharWidth(5) },
        );
      }),
      {
        id: "text keeps clear of every floating table that reaches it",
        numRuns: 200,
      },
    );
  },
  propertyTestTimeout(5_000),
);
