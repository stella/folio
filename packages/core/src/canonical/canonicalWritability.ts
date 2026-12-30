import { Result } from "better-result";

import { findStoryBody, type OpStory } from "@stll/docx-core/ops";

import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
  visitParagraphRuns,
} from "../docx/paragraphTraversal";
import { serializeParagraph } from "../docx/serializer/paragraphSerializer";
import {
  isCompositePict,
  replayableShapeAlternateContent,
} from "../docx/shapeAlternateContent";
import { sameSourceBlock } from "../docx/sourceBlockMatching";
import type { BlockContent, Document, Paragraph } from "../types/document";
import { changedWindow } from "./canonicalSeedContent";

/** Records a tracked change around, or in, may have no written form for. */
const NESTED_STRUCTURE: ReadonlySet<unknown> = new Set([
  "hyperlink",
  "preservedInline",
  "simpleField",
]);
const REVISIONS: ReadonlySet<unknown> = new Set([
  "insertion",
  "deletion",
  "moveFrom",
  "moveTo",
]);

// An operation leaves every paragraph it does not change the same object.
const nesting = new WeakMap<object, boolean>();
const writable = new WeakMap<Paragraph, boolean>();

/**
 * Whether a revision in `value` holds a link, a field or kept markup, at any
 * depth and in the text boxes it draws. The writer refuses nothing else.
 */
const nestsInRevision = (value: unknown, isRevised = false): boolean => {
  if (typeof value !== "object" || value === null) return false;
  if (Array.isArray(value))
    return value.some((item) => nestsInRevision(item, isRevised));
  const type = "type" in value ? value.type : undefined;
  if (isRevised && NESTED_STRUCTURE.has(type)) return true;
  const holds = isRevised || REVISIONS.has(type);
  const isCached = type === "paragraph" && !isRevised;
  const known = isCached ? nesting.get(value) : undefined;
  if (known !== undefined) return known;
  const nests = Object.values(value).some((child) =>
    nestsInRevision(child, holds),
  );
  if (isCached) nesting.set(value, nests);
  return nests;
};

const isWritable = (paragraph: Paragraph): boolean => {
  let known = writable.get(paragraph);
  if (known === undefined) {
    known =
      !nestsInRevision(paragraph) ||
      Result.try(() => serializeParagraph(paragraph)).isOk();
    writable.set(paragraph, known);
  }
  return known;
};

/** Whether a save can write a block and everything in it anew. */
const isBlockWritable = (block: BlockContent): boolean => {
  switch (block.type) {
    case "paragraph":
      return isWritable(block);
    case "table":
      return block.rows.every(({ cells }) =>
        cells.every(({ content }) => content.every(isBlockWritable)),
      );
    case "blockSdt":
    case "blockCustomXml":
      return block.content.every(isBlockWritable);
    default:
      return true;
  }
};

// A composite pict exposes its first text box for reading. A change beside
// it may rebuild the paragraph, but must still replay the entire drawing.
const changesCompositePict = (
  removed: readonly BlockContent[],
  added: readonly BlockContent[],
): boolean => {
  const originals = new Map<string, string>();
  let changed = false;
  const inspect = (blocks: readonly BlockContent[], before: boolean) => {
    visitBlockTreeRecords(blocks, (record) => {
      if (record.type === "paragraph")
        visitParagraphRuns(record, (run) => {
          for (const item of run.content) {
            if (item.type !== "shape" || !item.shape.id) continue;
            if (before) {
              if (!isCompositePict(item)) continue;
              const xml = replayableShapeAlternateContent(item);
              if (xml) originals.set(item.shape.id, xml);
            } else {
              const xml = originals.get(item.shape.id);
              if (xml && replayableShapeAlternateContent(item) !== xml)
                changed = true;
            }
          }
        });
      return BLOCK_TREE_DESCENT.descend;
    });
  };
  inspect(removed, true);
  if (originals.size) inspect(added, false);
  return changed;
};

type UnwritableEditOptions = {
  previous: Document;
  document: Document;
  /** Every story whose blocks differ from `previous`'s. */
  stories: readonly OpStory[];
};

/**
 * Whether an edit leaves a block it changed in a form no save can write, such
 * as a tracked deletion around a link in a link. A block the save reads as
 * unchanged is written from its source, whatever it holds; a table or content
 * control is one block, so a change in it writes all of it.
 */
export const leavesUnwritableBlock = ({
  previous,
  document,
  stories,
}: UnwritableEditOptions): boolean =>
  stories.some((story) => {
    const { removed, added } = changedWindow(
      findStoryBody(previous, story)?.content ?? [],
      findStoryBody(document, story)?.content ?? [],
    );
    if (changesCompositePict(removed, added)) return true;
    const unwritable = added.filter((block) => !isBlockWritable(block));
    if (unwritable.length === 0) return false;
    // Not by id: a file may repeat one or state none.
    const kept = removed.filter((block) => !isBlockWritable(block));
    return unwritable.some((block) => {
      const index = kept.findIndex((before) => sameSourceBlock(before, block));
      if (index === -1) return true;
      kept.splice(index, 1);
      return false;
    });
  });
