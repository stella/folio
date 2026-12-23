/** The cells of a table that carry borders or shading of their own. */
import { Result } from "better-result";

import type { Document } from "../model/document";
import { storyBody } from "./blocks";
import { DOCUMENT_OP_REFUSAL_REASONS, DocumentOpRefusal } from "./refusal";
import { tableRowAnchor, tableRowAt } from "./tableLocation";
import { locateThroughTextBoxes } from "./textBoxRouting";
import { DOCUMENT_OP_TYPES } from "./types";
import type { OpStory } from "./types";

/** Physical cells with direct borders or shading, including merge continuations. */
export const tableCellBorderAndFillTargets = (
  document: Document,
  address: { story: OpStory; blockId: string },
): Result<readonly string[], DocumentOpRefusal> => {
  const opType = DOCUMENT_OP_TYPES.SET_CELL_PROPS;
  const found = locateThroughTextBoxes(
    document,
    address.story,
    address.blockId,
  );
  const located = tableRowAt({
    opType,
    blockId: address.blockId,
    body: found && storyBody(document, found.story),
    location: found?.location,
  });
  if (located.isErr()) return located;
  const targets: string[] = [];
  for (const row of located.value.table.rows) {
    for (const cell of row.cells) {
      if (!cell.formatting?.borders && !cell.formatting?.shading) continue;
      const anchor = tableRowAnchor([{ type: "tableRow", cells: [cell] }]);
      if (anchor === undefined)
        return Result.err(
          new DocumentOpRefusal({
            opType,
            reason: DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
            message:
              "A cell with direct borders or shading has no addressable paragraph.",
          }),
        );
      targets.push(anchor);
    }
  }
  return Result.ok(targets);
};
