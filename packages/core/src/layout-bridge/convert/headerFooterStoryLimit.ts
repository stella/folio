/**
 * A header or footer story holds at most half the sheet height. The limit is
 * measured from the story's own first line, so the header and footer
 * distances and the page margins (`w:pgMar`, ECMA-376 §17.6.11) do not move
 * it. The first line that would end past the limit, and every in-flow block
 * after it, takes no height and paints nothing; the body then starts below
 * the last line that fits.
 *
 * A paragraph that loses lines keeps its block, so the objects anchored in it
 * keep their place: anchored objects never size the story. An in-flow table,
 * picture or text box that crosses the limit goes whole.
 */

import { measuredLineAdvance } from "../../layout-engine/lineFlow";
import type { FlowBlock, Measure } from "../../layout-engine/types";

/** Rounding slack, in px, for a line that ends on the limit. */
const LIMIT_TOLERANCE_PX = 0.01;

/** The tallest a header or footer story's flow may be on a sheet `pageHeight` tall. */
export const headerFooterStoryLimit = (pageHeight: number): number =>
  pageHeight / 2;

type HeaderFooterStory = {
  /** The story's blocks, as painted. */
  readonly blocks: FlowBlock[];
  /** The blocks as measured, index for index with `blocks`. */
  readonly measuredBlocks: readonly FlowBlock[];
  readonly measures: Measure[];
  /** The flow height each block takes, index for index with `blocks`. */
  readonly flowHeightOf: (block: FlowBlock, measure: Measure) => number;
  readonly pageHeight: number;
};

/**
 * `story` cut to the half-sheet limit: the blocks and measures that still
 * paint, index for index. A story within the limit comes back as it is.
 */
export function limitHeaderFooterStory({
  blocks,
  measuredBlocks,
  measures,
  flowHeightOf,
  pageHeight,
}: HeaderFooterStory): { blocks: FlowBlock[]; measures: Measure[] } {
  const limit = headerFooterStoryLimit(pageHeight) + LIMIT_TOLERANCE_PX;
  let total = 0;
  for (const [index, block] of blocks.entries()) {
    const measure = measures[index];
    if (measure !== undefined) total += flowHeightOf(block, measure);
  }
  if (total <= limit) return { blocks, measures };

  const keptBlocks: FlowBlock[] = [];
  const keptMeasures: Measure[] = [];
  let top = 0;
  let cut = false;
  for (const [index, block] of blocks.entries()) {
    const measure = measures[index];
    if (measure === undefined) continue;
    const height = flowHeightOf(block, measure);
    if (height === 0 || (!cut && top + height <= limit)) {
      keptBlocks.push(block);
      keptMeasures.push(measure);
      top += height;
      continue;
    }
    if (measure.kind === "paragraph") {
      const measured = measuredBlocks[index];
      const before =
        cut || measured?.kind !== "paragraph"
          ? 0
          : (measured.attrs?.spacing?.before ?? 0);
      let bottom = top + before;
      let fits = 0;
      if (!cut) {
        for (const line of measure.lines) {
          const next = bottom + measuredLineAdvance(line);
          if (next > limit) break;
          bottom = next;
          fits += 1;
        }
      }
      keptBlocks.push(block);
      if (fits === measure.lines.length && fits > 0) {
        // Every line fits; only the space after reaches past the limit.
        keptMeasures.push(measure);
        top += height;
        continue;
      }
      keptMeasures.push({
        kind: "paragraph",
        lines: measure.lines.slice(0, fits),
        totalHeight: fits === 0 ? 0 : bottom - top,
      });
      top = fits === 0 ? top : bottom;
    }
    cut = true;
  }
  return { blocks: keptBlocks, measures: keptMeasures };
}
