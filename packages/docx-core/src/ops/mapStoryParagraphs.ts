import type { BlockContent, Paragraph } from "../model/document";

const mapChanges = <T>(items: T[], map: (item: T) => T): T[] => {
  let changed: T[] | undefined;
  for (const [index, item] of items.entries()) {
    const next = map(item);
    if (next !== item) (changed ??= items.slice())[index] = next;
  }
  return changed ?? items;
};

/** Map a story in reading order, retaining every untouched branch. */
export const mapStoryParagraphs = (
  blocks: BlockContent[],
  map: (paragraph: Paragraph) => Paragraph,
): BlockContent[] => {
  return mapChanges(blocks, (block): BlockContent => {
    switch (block.type) {
      case "paragraph":
        return map(block);
      case "table": {
        const rows = mapChanges(block.rows, (row) => {
          const cells = mapChanges(row.cells, (cell) => {
            const content = mapStoryParagraphs(cell.content, map);
            return content === cell.content ? cell : { ...cell, content };
          });
          return cells === row.cells ? row : { ...row, cells };
        });
        return rows === block.rows ? block : { ...block, rows };
      }
      case "blockSdt":
      case "blockCustomXml": {
        const content = mapStoryParagraphs(block.content, map);
        return content === block.content ? block : { ...block, content };
      }
      default:
        return block;
    }
  });
};
