/** A cell span read through its owner. */

import { gridSpanInColumns } from "@stll/docx-core/model";

type Cell = { formatting?: { gridSpan?: number } };

export const columnsOf = (cells: readonly Cell[]): number =>
  cells.reduce(
    (count, cell) => count + gridSpanInColumns(cell.formatting?.gridSpan),
    0,
  );

export const numericDefault = (gridSpan = 1) => gridSpan;
