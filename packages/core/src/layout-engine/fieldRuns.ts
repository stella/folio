import type { FieldRun, FlowBlock, Run } from "./types";

/**
 * Visits every run in a block, through tables and text boxes, in source
 * order. `inHiddenRow` tells a run whose table row is not shown.
 */
export function forEachBlockRun(
  block: FlowBlock,
  visit: (run: Run, inHiddenRow: boolean) => void,
  inHiddenRow = false,
): void {
  if (block.kind === "paragraph") {
    for (const run of block.runs) {
      visit(run, inHiddenRow);
    }
  } else if (block.kind === "table") {
    for (const row of block.rows) {
      for (const cell of row.cells) {
        for (const cellBlock of cell.blocks) {
          forEachBlockRun(cellBlock, visit, inHiddenRow || row.hidden === true);
        }
      }
    }
  } else if (block.kind === "textBox") {
    for (const child of block.content) {
      forEachBlockRun(child, visit, inHiddenRow);
    }
  }
}

/** Every field run in a block, through tables and text boxes, in source order. */
export function collectFieldRuns(block: FlowBlock, out: FieldRun[]): void {
  forEachBlockRun(block, (run) => {
    if (run.kind === "field") {
      out.push(run);
    }
  });
}
