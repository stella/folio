import type { Paragraph, TableCell, TableCellBlock } from "./content";

/**
 * Whether a cell carries content a vertical-merge continuation must not hide.
 * The reader keeps such a continuation as a cell of its own.
 */
export function tableCellHasMeaningfulContent(cell: TableCell): boolean {
  return cell.content.some(blockHasMeaningfulContent);
}

function blockHasMeaningfulContent(block: TableCellBlock): boolean {
  // Markup the cell carries is content, even though folio cannot read it.
  if (block.type === "preservedBlock") {
    return true;
  }
  // A delimiter is not content, but a cell holding one is not empty either:
  // pruning it would take the bookmark, comment or move range with it.
  if (
    block.type === "bookmarkStart" ||
    block.type === "bookmarkEnd" ||
    block.type === "commentRangeStart" ||
    block.type === "commentRangeEnd" ||
    block.type === "moveFromRangeStart" ||
    block.type === "moveFromRangeEnd" ||
    block.type === "moveToRangeStart" ||
    block.type === "moveToRangeEnd"
  ) {
    return true;
  }
  if (block.type === "table") {
    return block.rows.some((row) =>
      row.cells.some((cell) => tableCellHasMeaningfulContent(cell)),
    );
  }
  if (block.type === "blockSdt" || block.type === "blockCustomXml") {
    // The wrapper carries authored structure even when its children are empty.
    return true;
  }

  return block.content.some(paragraphContentHasMeaningfulContent);
}

function paragraphContentHasMeaningfulContent(
  content: Paragraph["content"][number],
): boolean {
  if (content.type === "run") {
    return content.content.some(
      (item) => item.type !== "text" || item.text.length > 0,
    );
  }
  if (content.type === "hyperlink") {
    return content.children.some(paragraphContentHasMeaningfulContent);
  }
  if (
    content.type === "insertion" ||
    content.type === "deletion" ||
    content.type === "moveFrom" ||
    content.type === "moveTo"
  ) {
    return content.content.some(paragraphContentHasMeaningfulContent);
  }
  return true;
}
