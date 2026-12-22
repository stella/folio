import {
  type DocumentBody,
  type TableCell,
  tableReviewGeometry,
  tableWithPhysicalColumns,
} from "@stll/docx-core/model";
import { idKey, storyBodyParagraphIds } from "@stll/docx-core/ops";

import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
} from "../docx/paragraphTraversal";
import { calculateRowSpans } from "../docx/verticalMergeProjection";

/** Review-only cells and folded continuations retain ids outside the visible grid. */
const snapshotIds = (content: DocumentBody["content"]) => {
  const ids = storyBodyParagraphIds({ content });
  const hidden = new Set<string>();
  const hide = (cell: TableCell) => {
    for (const id of storyBodyParagraphIds({ content: cell.content }))
      hidden.add(idKey(id));
  };
  visitBlockTreeRecords(content, (record) => {
    if (record.type === "table") {
      const geometry = tableReviewGeometry(record);
      if (geometry !== undefined)
        for (const row of record.rows)
          for (const cell of row.cells)
            if (!geometry.holdsCell(cell)) hide(cell);
      const spans = calculateRowSpans(tableWithPhysicalColumns(record));
      for (const { continuationCells } of spans.values())
        continuationCells?.forEach(hide);
    }
    return BLOCK_TREE_DESCENT.descend;
  });
  return hidden.size === 0 ? ids : ids.filter((id) => !hidden.has(idKey(id)));
};

type ParagraphsPutInOptions = {
  before: DocumentBody;
  after: DocumentBody;
};

/** Only shared edges can be ignored. A moved block inside the edit still owns its id. */
export const paragraphsPutIn = ({
  before: { content: before },
  after: { content: after },
}: ParagraphsPutInOptions): readonly string[] => {
  if (before === after) return [];
  let start = 0;
  let oldEnd = before.length;
  let newEnd = after.length;
  while (start < oldEnd && start < newEnd && before[start] === after[start])
    start += 1;
  while (
    oldEnd > start &&
    newEnd > start &&
    before[oldEnd - 1] === after[newEnd - 1]
  ) {
    oldEnd -= 1;
    newEnd -= 1;
  }
  if (start === newEnd) return [];
  const known = new Set(snapshotIds(before.slice(start, oldEnd)).map(idKey));
  return snapshotIds(after.slice(start, newEnd)).filter(
    (id) => !known.has(idKey(id)),
  );
};
