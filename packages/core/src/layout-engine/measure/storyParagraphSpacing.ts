import { measuredLineAdvance } from "../lineFlow";
import { resolveParagraphGap } from "../paragraphSpacing";
import type { FlowBlock, Measure, ParagraphMeasure } from "../types";

type CollapseStoryParagraphSpacingOptions = {
  /** The story's blocks as measured. */
  readonly blocks: readonly FlowBlock[];
  /** Their measures, index for index with `blocks`. */
  readonly measures: Measure[];
  /** The height a block takes in the story's flow; zero when it is out of it. */
  readonly flowHeightOf: (block: FlowBlock, measure: Measure) => number;
};

/**
 * The space above the lines of a footnote's block. Its measured height holds
 * the paragraph's spacing, so both painters and the page cuts start its lines
 * below this. A block measured to no height holds none.
 */
export const noteSpaceBefore = (
  block: FlowBlock | undefined,
  measure: Measure,
): number =>
  block?.kind === "paragraph" &&
  measure.kind === "paragraph" &&
  measure.totalHeight > 0
    ? (block.attrs?.spacing?.before ?? 0)
    : 0;

/** The space a measured paragraph holds below its last line. */
const spaceBelowLines = (measure: ParagraphMeasure, before: number): number =>
  measure.lines.reduce(
    (space, line) => space - measuredLineAdvance(line),
    measure.totalHeight - before,
  );

/**
 * A header, a footer, a footnote or a note separator stacks its blocks by their
 * measured heights, and a paragraph's height holds its space before and its
 * space after. As in the body, the first gives up the overlap unless the
 * document adds the two sides.
 */
export const collapseStoryParagraphSpacing = ({
  blocks,
  measures,
  flowHeightOf,
}: CollapseStoryParagraphSpacingOptions): Measure[] => {
  const collapsed = measures.slice();
  let lead: { index: number; before: number; after: number } | null = null;
  for (const [index, measure] of measures.entries()) {
    const block = blocks[index];
    if (block === undefined || flowHeightOf(block, measure) === 0) {
      continue;
    }
    if (block.kind !== "paragraph") {
      lead = null;
      continue;
    }
    const before = block.attrs?.spacing?.before ?? 0;
    const previous = lead === null ? undefined : collapsed[lead.index];
    if (lead !== null && previous?.kind === "paragraph") {
      const shared = Math.min(
        lead.after +
          before -
          resolveParagraphGap({
            before,
            adjacent: block.attrs?.spacing?.adjacent,
            after: lead.after,
          }),
        spaceBelowLines(previous, lead.before),
      );
      if (shared > 0) {
        collapsed[lead.index] = {
          ...previous,
          totalHeight: previous.totalHeight - shared,
        };
      }
    }
    lead = { index, before, after: block.attrs?.spacing?.after ?? 0 };
  }
  return collapsed;
};
