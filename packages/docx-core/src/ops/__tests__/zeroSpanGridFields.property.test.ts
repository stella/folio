/**
 * A cell's span of 0, 1 or none covers one column (MS-OI29500 §2.1.130), so
 * the grid fields a column edit or merge compares treat them as one value.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { TableCell } from "../../model/document";
import {
  CELL_GRID_FIELDS,
  CELL_SPAN_FIELDS,
  restatedCell,
  statesOwnGrid,
} from "../tablePropertyGeometry";

setDefaultTimeout(propertyTestTimeout(30_000));

const ONE_COLUMN_SPANS = [undefined, 0, 1] as const;
type OneColumnSpan = (typeof ONE_COLUMN_SPANS)[number];

const cellOf = (live: OneColumnSpan, recorded: OneColumnSpan): TableCell => ({
  type: "tableCell",
  content: [],
  ...(live === undefined ? {} : { formatting: { gridSpan: live } }),
  propertyChanges: [
    {
      type: "tableCellPropertyChange",
      info: { id: 1, author: "A" },
      previousFormatting: recorded === undefined ? {} : { gridSpan: recorded },
    },
  ],
});

test("one-column spans compare as the same grid", async () => {
  await assertProperty(
    fc.property(
      fc.constantFrom(...ONE_COLUMN_SPANS),
      fc.constantFrom(...ONE_COLUMN_SPANS),
      fc.constantFrom(...ONE_COLUMN_SPANS),
      (live, recorded, edited) => {
        const cell = cellOf(live, recorded);
        expect(
          statesOwnGrid(
            cell.propertyChanges,
            cell.formatting,
            CELL_SPAN_FIELDS,
          ),
        ).toBe(true);
        const after: TableCell = {
          type: "tableCell",
          content: [],
          ...(edited === undefined ? {} : { formatting: { gridSpan: edited } }),
        };
        expect(restatedCell(cell, after, CELL_GRID_FIELDS).isOk()).toBe(true);
      },
    ),
    {
      id: "one-column cell spans compare as the same grid",
      numRuns: 27,
      examples: [[0, undefined, undefined]],
    },
  );
});
