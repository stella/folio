import type {
  BlockContent,
  BlockCustomXml,
  BlockSdt,
  Paragraph,
  SectionProperties,
} from "./content";
import type { WritableRecord } from "./deepReadonly";

/**
 * A paragraph that ends a section of the body. The paragraph itself (its
 * `paraId`) names the break: breaks in one block container share that block,
 * so no position in the body's own block list tells them apart.
 */
export type SectionBreak = WritableRecord & {
  paragraph: Paragraph;
  properties: SectionProperties;
};

/** What ends a section: a paragraph, or the end of the body. */
export type SectionEnd =
  | (WritableRecord & { type: "paragraph" } & SectionBreak)
  | (WritableRecord & { type: "body" });

/** A section's top-level blocks, and what ends it. */
export type SectionGroup = WritableRecord & {
  content: BlockContent[];
  end: SectionEnd;
};

/**
 * The page setup of a section the package states none for: US Letter with
 * margins of one inch, as the parser reads a body without a `w:sectPr`.
 */
export const defaultSectionProperties = (): SectionProperties => ({
  pageWidth: 12_240,
  pageHeight: 15_840,
  orientation: "portrait",
  marginTop: 1440,
  marginBottom: 1440,
  marginLeft: 1440,
  marginRight: 1440,
  headerDistance: 720,
  footerDistance: 720,
  gutter: 0,
  columnCount: 1,
  columnSpace: 720,
  equalWidth: true,
  sectionStart: "nextPage",
  verticalAlign: "top",
});

type StoryBlock = Exclude<BlockContent, BlockSdt | BlockCustomXml>;

/**
 * The blocks of a story, in reading order, with those inside block
 * containers: `w:sdtContent` and `w:customXml` hold the same paragraphs as the
 * body (ECMA-376-1, 17.5.2 and 17.5.1), so one of them ends a section there
 * too. A table comes as one block, since no paragraph in a cell ends a section
 * of the body.
 */
function* storyBlocks(content: readonly BlockContent[]): Generator<StoryBlock> {
  for (const block of content) {
    if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      yield* storyBlocks(block.content);
    } else {
      yield block;
    }
  }
}

/** The paragraphs that end a section, in reading order: break `i` ends section `i`. */
export const sectionBreaks = (
  content: readonly BlockContent[],
): SectionBreak[] => {
  const breaks: SectionBreak[] = [];
  for (const block of storyBlocks(content)) {
    if (block.type === "paragraph" && block.sectionProperties !== undefined)
      breaks.push({ paragraph: block, properties: block.sectionProperties });
  }
  return breaks;
};

/**
 * The body's blocks as its sections hold them, in document order.
 *
 * A block container is never split: it belongs whole to the section it opens
 * in, and a section that starts and ends inside it holds no block of its own.
 * The body ends the last section only when a block, in a container or not,
 * follows the last break; a body without any break is one section.
 */
export const sectionGroups = (
  content: readonly BlockContent[],
): SectionGroup[] => {
  const groups: SectionGroup[] = [];
  let current: BlockContent[] = [];
  let isOpen = false;
  for (const block of content) {
    current.push(block);
    isOpen = true;
    for (const inner of storyBlocks([block])) {
      if (inner.type !== "paragraph" || inner.sectionProperties === undefined) {
        isOpen = true;
        continue;
      }
      isOpen = false;
      groups.push({
        content: current,
        end: {
          type: "paragraph",
          paragraph: inner,
          properties: inner.sectionProperties,
        },
      });
      current = [];
    }
  }
  if (isOpen || groups.length === 0) {
    groups.push({ content: current, end: { type: "body" } });
  }
  return groups;
};

type SectionBreakUpdate = (
  sectionBreak: SectionBreak,
  sectionIndex: number,
) => Paragraph;

/**
 * `content` with each paragraph that ends a section replaced by what `update`
 * returns. Only the records on the way to a replaced paragraph are rebuilt.
 */
export const updateSectionBreaks = (
  content: readonly BlockContent[],
  update: SectionBreakUpdate,
): BlockContent[] => {
  let sectionIndex = 0;
  const visit = (blocks: readonly BlockContent[]): BlockContent[] =>
    blocks.map((block) => {
      if (block.type === "blockSdt" || block.type === "blockCustomXml") {
        const inner = visit(block.content);
        return inner.every((child, index) => child === block.content[index])
          ? block
          : { ...block, content: inner };
      }
      if (block.type !== "paragraph" || block.sectionProperties === undefined)
        return block;
      const updated = update(
        { paragraph: block, properties: block.sectionProperties },
        sectionIndex,
      );
      sectionIndex += 1;
      return updated;
    });
  return visit(content);
};
