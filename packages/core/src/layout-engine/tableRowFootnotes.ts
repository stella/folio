import type { FlowBlock, TableBlock } from "./types";

/** The notes a table row refers to, in reading order, each once. */
export function collectTableRowFootnoteIds(
  row: TableBlock["rows"][number] | undefined,
  footnoteHeightById: Map<number, number> | undefined,
): number[] {
  // A hidden row shows nothing, its footnote references included, so a note
  // only it refers to neither reserves room nor paints.
  if (!row || !footnoteHeightById || row.hidden) {
    return [];
  }

  const ids: number[] = [];
  const walk = (blocks: FlowBlock[]): void => {
    for (const block of blocks) {
      if (block.kind === "paragraph") {
        for (const run of block.runs) {
          if (
            run.kind === "text" &&
            run.footnoteRefId !== undefined &&
            footnoteHeightById.has(run.footnoteRefId) &&
            !ids.includes(run.footnoteRefId)
          ) {
            ids.push(run.footnoteRefId);
          }
        }
        continue;
      }
      if (block.kind === "table") {
        for (const nestedRow of block.rows) {
          if (nestedRow.hidden) {
            continue;
          }
          for (const cell of nestedRow.cells) {
            walk(cell.blocks);
          }
        }
        continue;
      }
      if (block.kind === "textBox") {
        walk(block.content);
      }
    }
  };

  for (const cell of row.cells) {
    walk(cell.blocks);
  }
  return ids;
}
