import type { FieldRun, FlowBlock, ParagraphBlock, Run } from "./types";

/** A run of the flow, or a paragraph itself. */
export type RunOrParagraph = Run | ParagraphBlock;

/**
 * Visits every paragraph in a block and its runs, through tables and text
 * boxes, in source order. `inHiddenRow` tells one whose table row is not shown.
 */
export function forEachBlockContent(
  block: FlowBlock,
  visit: (content: RunOrParagraph, inHiddenRow: boolean) => void,
  inHiddenRow = false,
): void {
  if (block.kind === "paragraph") {
    visit(block, inHiddenRow);
    for (const run of block.runs) {
      visit(run, inHiddenRow);
    }
  } else if (block.kind === "table") {
    for (const row of block.rows) {
      for (const cell of row.cells) {
        for (const cellBlock of cell.blocks) {
          forEachBlockContent(
            cellBlock,
            visit,
            inHiddenRow || row.hidden === true,
          );
        }
      }
    }
  } else if (block.kind === "textBox") {
    for (const child of block.content) {
      forEachBlockContent(child, visit, inHiddenRow);
    }
  }
}

/** Every field run in a block, through tables and text boxes, in source order. */
export function collectFieldRuns(block: FlowBlock, out: FieldRun[]): void {
  forEachBlockContent(block, (content) => {
    if (content.kind === "field") {
      out.push(content);
    }
  });
}
