import { describe, expect, test } from "bun:test";

import { hitTestTableCell } from "../layout-bridge/engine/hitTest";
import { layoutDocument } from "../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import type {
  ParagraphBlock,
  TableBlock,
  TableCell,
} from "../layout-engine/types";
import { buildDisplayList } from "./build/buildDisplayList";
import type { DisplayHitRegion, DisplayRect } from "./types";

const PAGE = {
  pageSize: { w: 400, h: 320 },
  margins: { top: 30, right: 30, bottom: 30, left: 30 },
};

const PM_STRIDE = 10;

const cell = (
  id: string,
  pmStart: number,
  lines: number,
  extra: Partial<TableCell> = {},
): TableCell => ({
  id,
  blocks: Array.from({ length: lines }, (_, index): ParagraphBlock => {
    const start = pmStart + index * PM_STRIDE;
    return {
      kind: "paragraph",
      id: `${id}-${String(index)}`,
      pmStart: start,
      pmEnd: start + 4,
      runs: [
        { kind: "text", text: "Ab", pmStart: start + 1, pmEnd: start + 3 },
      ],
    };
  }),
  ...extra,
});

/**
 * Row 0 repeats as the header. Its first cell spans into row 1 and sits at
 * the bottom of its box; the header shows that box down to row 0 only.
 */
const TABLE: TableBlock = {
  kind: "table",
  id: "t",
  columnWidths: [170, 170],
  rows: [
    {
      id: "r0",
      isHeader: true,
      cells: [
        cell("head", 2, 1, { rowSpan: 2, verticalAlign: "bottom" }),
        cell("side", 100, 3),
      ],
    },
    { id: "r1", cells: [cell("under", 200, 4)] },
    ...Array.from({ length: 30 }, (_, index) => ({
      id: `body${String(index)}`,
      cells: [
        cell(`l${String(index)}`, 1000 + index * 2 * PM_STRIDE, 1),
        cell(`r${String(index)}`, 1000 + (index * 2 + 1) * PM_STRIDE, 1),
      ],
    })),
  ],
};

const regionRect = (
  regions: readonly DisplayHitRegion[],
  blockId: string,
): DisplayRect | undefined => {
  for (const region of regions) {
    if (region.model?.blockId === blockId) {
      return region.rect;
    }
    const nested = regionRect(region.children, blockId);
    if (nested) {
      return nested;
    }
  }
  return undefined;
};

describe("table hit testing under a repeated header", () => {
  test("maps a merged header cell's content at the top the header paints it", () => {
    withFakeTextMeasure(
      () => {
        const measures = measureBlocks(
          resolveEffectiveParagraphSpacingTree([TABLE]),
          PAGE.pageSize.w - PAGE.margins.left - PAGE.margins.right,
          NO_FIELD_VALUES,
        );
        const measure = measures.at(0);
        if (measure?.kind !== "table") {
          throw new Error("Expected the table measure");
        }
        const layout = layoutDocument(
          resolveEffectiveParagraphSpacingTree([TABLE]),
          measures,
          PAGE,
        );
        const list = buildDisplayList({
          layout,
          blockLookup: new Map([["t", { block: TABLE, measure }]]),
        });
        const pageIndex = layout.pages.findIndex(({ fragments }) =>
          fragments.some(
            (fragment) =>
              fragment.kind === "table" && (fragment.headerRowCount ?? 0) > 0,
          ),
        );
        const page = layout.pages[pageIndex];
        const line = regionRect(list.pages[pageIndex]?.regions ?? [], "head-0");
        if (!page || !line) {
          throw new Error("Expected a page that repeats the header's line");
        }
        const pageY = line.yPx + 0.5;
        const hit = hitTestTableCell(
          { pageIndex, page, pageY },
          [TABLE],
          measures,
          { x: line.xPx + 1, y: pageY },
        );
        expect(hit?.rowIndex).toBe(0);
        expect(hit?.cellLocalY ?? Number.NaN).toBeCloseTo(0.5, 2);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });
});
