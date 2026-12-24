/**
 * Footnote and endnote reference detection: collects note references from a
 * document.
 */

import type { FlowBlock } from "../../layout-engine/types";

/** Where a note's reference mark comes from (`w:customMarkFollows`). */
export const NOTE_MARK_SOURCE: {
  readonly automatic: "automatic";
  readonly custom: "custom";
} = {
  automatic: "automatic",
  custom: "custom",
};

export type NoteMarkSource =
  (typeof NOTE_MARK_SOURCE)[keyof typeof NOTE_MARK_SOURCE];

export type NoteReference = {
  noteId: number;
  mark: NoteMarkSource;
  pmPos: number;
};

/**
 * Runs with `idKey` set, in document order: the note references a block list
 * makes, through table cells (and tables within cells) and text boxes.
 */
export function collectNoteRefs(
  blocks: readonly FlowBlock[],
  idKey: "footnoteRefId" | "endnoteRefId",
): NoteReference[] {
  const refs: NoteReference[] = [];

  const walk = (containerBlocks: readonly FlowBlock[]): void => {
    for (const block of containerBlocks) {
      if (block.kind === "paragraph") {
        for (const run of block.runs) {
          if (run.kind !== "text") {
            continue;
          }
          const noteId = run[idKey];
          if (noteId !== undefined) {
            refs.push({
              noteId,
              mark: run.noteMarkSource ?? NOTE_MARK_SOURCE.automatic,
              pmPos: run.pmStart ?? 0,
            });
          }
        }
      } else if (block.kind === "table") {
        for (const row of block.rows) {
          for (const cell of row.cells) {
            walk(cell.blocks);
          }
        }
      } else if (block.kind === "textBox") {
        walk(block.content);
      }
    }
  };

  walk(blocks);
  return refs;
}
