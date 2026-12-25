import { panic } from "better-result";

import type {
  FlowBlock,
  Measure,
  Page,
  TableRowMeasure,
} from "../../layout-engine/types";
import { buildBookmarkPageMap } from "../bookmarkPages";
import { createFlowPlaces } from "../flowPlaces";

const LINE_HEIGHT = 20;

/** One line per paragraph, and rows one line high. */
const measureOf = (block: FlowBlock): Measure => {
  switch (block.kind) {
    case "paragraph":
      return {
        kind: "paragraph",
        totalHeight: LINE_HEIGHT,
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 0,
            toChar: 0,
            width: 0,
            ascent: 16,
            descent: 4,
            lineHeight: LINE_HEIGHT,
          },
        ],
      };
    case "table":
      return {
        kind: "table",
        rows: block.rows.map((): TableRowMeasure => ({
          cells: [],
          height: LINE_HEIGHT,
        })),
        columnWidths: [],
        totalWidth: 0,
        totalHeight: LINE_HEIGHT * block.rows.length,
      };
    case "textBox":
      return {
        kind: "textBox",
        width: block.width,
        height: LINE_HEIGHT,
        cornerRadius: 0,
        contentInsets: { top: 0, right: 0, bottom: 0, left: 0 },
        innerMeasures: [],
      };
    default:
      return panic(`no measure for a ${block.kind}`);
  }
};

/** The bookmark pages of blocks laid out on pages given by hand. */
export const bookmarkPageMap = (
  pages: readonly Page[],
  blocks: readonly FlowBlock[],
) =>
  buildBookmarkPageMap(
    createFlowPlaces({ blocks, measures: blocks.map(measureOf), pages }),
  );
