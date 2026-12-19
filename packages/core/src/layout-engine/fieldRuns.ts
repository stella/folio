import type { FieldRun, FlowBlock } from "./types";

/** Every field run in a block, through tables and text boxes, in source order. */
export function collectFieldRuns(block: FlowBlock, out: FieldRun[]): void {
  if (block.kind === "paragraph") {
    for (const run of block.runs) {
      if (run.kind === "field") {
        out.push(run);
      }
    }
  } else if (block.kind === "table") {
    for (const row of block.rows) {
      for (const cell of row.cells) {
        for (const cellBlock of cell.blocks) {
          collectFieldRuns(cellBlock, out);
        }
      }
    }
  } else if (block.kind === "textBox") {
    for (const child of block.content) {
      collectFieldRuns(child, out);
    }
  }
}
