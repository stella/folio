import type { BlockId, FlowBlock, Page } from "../layout-engine/types";
import type { BookmarkPage } from "./fieldContext";

// Only an outermost block has fragments: what stands in a cell belongs to the
// outer table's row, and what stands in a text box to the box.
type Anchor = { blockId: BlockId; row?: number };
type BookmarkIndex = {
  blocks: Map<BlockId, string[]>;
  tables: Map<BlockId, Map<number, string[]>>;
};

/**
 * Map each bookmark name to the page its anchoring paragraph lands on, numbered
 * as its section numbers it,
 * for PAGEREF resolution. Computed as a post-pass over a finished layout: walk
 * pages -> fragments -> the source block's bookmarks. A bookmark whose paragraph
 * splits across pages takes the first (lowest) page it appears on, matching how
 * Word resolves a PAGEREF to the start of the bookmark.
 */
export function buildBookmarkPageMap(
  pages: readonly Page[],
  blocks: readonly FlowBlock[],
): Map<string, BookmarkPage> {
  const index: BookmarkIndex = { blocks: new Map(), tables: new Map() };
  for (const block of blocks) {
    collectBookmarkAnchors(block, { blockId: block.id }, index);
  }

  const pageByBookmark = new Map<string, BookmarkPage>();
  if (index.blocks.size === 0 && index.tables.size === 0) return pageByBookmark;

  for (const page of pages) {
    for (const fragment of page.fragments) {
      const names = index.blocks.get(fragment.blockId);
      if (names) assignBookmarkPage(pageByBookmark, names, page);
      if (fragment.kind !== "table") continue;

      const rows = index.tables.get(fragment.blockId);
      if (!rows) continue;
      for (let row = fragment.fromRow; row < fragment.toRow; row++) {
        const rowNames = rows.get(row);
        if (rowNames) assignBookmarkPage(pageByBookmark, rowNames, page);
      }
    }
  }

  return pageByBookmark;
}

function collectBookmarkAnchors(
  block: FlowBlock,
  anchor: Anchor,
  index: BookmarkIndex,
): void {
  if (block.kind === "paragraph") {
    if (!block.bookmarks || block.bookmarks.length === 0) return;
    if (anchor.row === undefined) {
      appendNames(index.blocks, anchor.blockId, block.bookmarks);
    } else {
      let rows = index.tables.get(anchor.blockId);
      if (!rows) {
        rows = new Map();
        index.tables.set(anchor.blockId, rows);
      }
      appendNames(rows, anchor.row, block.bookmarks);
    }
    return;
  }

  if (block.kind === "table") {
    for (const [rowIndex, row] of block.rows.entries()) {
      const cellAnchor =
        anchor.blockId === block.id
          ? { blockId: block.id, row: rowIndex }
          : anchor;
      for (const cell of row.cells) {
        for (const child of cell.blocks) {
          collectBookmarkAnchors(child, cellAnchor, index);
        }
      }
    }
  } else if (block.kind === "textBox") {
    for (const child of block.content) {
      collectBookmarkAnchors(child, anchor, index);
    }
  }
}

function appendNames<K>(
  index: Map<K, string[]>,
  key: K,
  names: readonly string[],
): void {
  const existing = index.get(key);
  if (!existing) index.set(key, [...names]);
  else for (const name of names) existing.push(name);
}

function assignBookmarkPage(
  pageByBookmark: Map<string, BookmarkPage>,
  names: readonly string[],
  { logicalNumber, logicalNumberFormat }: Page,
): void {
  for (const name of names) {
    if (!pageByBookmark.has(name)) {
      pageByBookmark.set(name, {
        number: logicalNumber,
        ...(logicalNumberFormat === undefined
          ? {}
          : { format: logicalNumberFormat }),
      });
    }
  }
}
