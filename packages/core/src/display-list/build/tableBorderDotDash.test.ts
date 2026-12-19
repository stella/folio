import { expect, test } from "bun:test";

import { convertCellBorderSpecToLayout } from "../../layout-bridge/convert/flowBorders";
import { layoutDocument } from "../../layout-engine/index";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type { TableBlock } from "../../layout-engine/types";
import { fakeDocument } from "../../layout-painter/__tests__/fakeDom";
import { testPageFields } from "../../layout-painter/__tests__/testPageFields";
import {
  renderTableFragment,
  TABLE_CLASS_NAMES,
} from "../../layout-painter/renderTable";
import { paintPage } from "../../pdf/paint";
import { renderDisplayListToDom } from "../dom/renderDisplayListToDom";
import { buildDisplayList } from "./buildDisplayList";

function dashStops(gradient: string) {
  return Array.from(
    gradient.matchAll(
      /(transparent|#[\da-f]{6}|rgb\([^)]+\)) ([\d.]+)px(?: ([\d.]+)px)?/gu,
    ),
  ).flatMap(([, color, from, to]) =>
    (to === undefined ? [from] : [from, to]).map((stop) => ({
      painted: color !== "transparent",
      at: Number(stop),
    })),
  );
}

test.each([
  { style: "dashed", dashArray: [8, 8] },
  { style: "dotDash", dashArray: [14, 6, 6, 6] },
  { style: "dashSmallGap", dashArray: [8, 2] },
  { style: "dotDotDash", dashArray: [12, 4, 4, 4, 4, 4] },
] as const)(
  "a $style table edge paints its authored thickness and period",
  ({ style, dashArray }) => {
    withFakeTextMeasure(() => {
      // The authored 1.5pt width is 2px at 96dpi.
      const top = convertCellBorderSpecToLayout({ style, size: 12 });
      if (!top) throw new Error("Expected a visible table border");
      const table: TableBlock = {
        kind: "table",
        id: "dot-dash-table",
        columnWidths: [120],
        rows: [
          {
            id: "row",
            cells: [
              {
                id: "cell",
                borders: { top },
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [
                  {
                    kind: "paragraph",
                    id: "text",
                    runs: [{ kind: "text", text: "Cell" }],
                  },
                ],
              },
            ],
          },
        ],
      };
      const pageSize = { w: 480, h: 640 };
      const margins = { top: 48, right: 48, bottom: 48, left: 48 };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([table]),
        pageSize.w - margins.left - margins.right,
        NO_FIELD_VALUES,
      );
      const measure = measures.at(0);
      if (measure?.kind !== "table")
        throw new Error("Expected a table measure");
      const layout = layoutDocument(
        resolveEffectiveParagraphSpacingTree([table]),
        measures,
        { pageSize, margins },
      );
      const blockLookup = new Map([
        [String(table.id), { block: table, measure }],
      ]);
      const list = buildDisplayList({ layout, blockLookup });
      const displayPage = list.pages.at(0);
      const fragment = layout.pages.at(0)?.fragments.at(0);
      if (!displayPage || fragment?.kind !== "table")
        throw new Error("Expected a painted table");
      const lines = displayPage.primitives.filter(
        ({ kind }) => kind === "line",
      );
      expect(lines.map(({ stroke }) => stroke.thicknessPx)).toEqual([2]);

      const page = renderDisplayListToDom(list, { doc: fakeDocument }).at(0);
      const periods = Array.from(page?.querySelectorAll("div") ?? [])
        .map(({ style: elementStyle }) => elementStyle.background)
        .filter((background) =>
          background?.startsWith("repeating-linear-gradient("),
        );
      expect(periods).toHaveLength(1);

      let position = 0;
      const expectedStops = dashArray.flatMap((length, index) => {
        const from = position;
        position += length;
        const painted = index % 2 === 0;
        return [
          { painted, at: from },
          { painted, at: position },
        ];
      });
      expect(dashStops(periods.at(0) ?? "")).toEqual(expectedStops);

      const legacy = renderTableFragment(
        fragment,
        table,
        measure,
        { ...testPageFields(), section: "body" },
        { document: fakeDocument },
      );
      const cell = legacy.querySelector<HTMLElement>(
        `.${TABLE_CLASS_NAMES.cell}`,
      );
      expect(cell?.style.paddingTop).toBe("2px");
      expect(dashStops(cell?.style.backgroundImage ?? "")).toEqual(
        expectedStops,
      );

      const pdfContent = paintPage({
        page: { ...displayPage, primitives: lines },
        fonts: new Map(),
        images: new Set(),
        pictures: new Map(),
      });
      expect(
        pdfContent
          .flatMap((part) => (part.kind === "literal" ? [part.text] : []))
          .join(""),
      ).toContain(`[${dashArray.join(" ")}] 0 d`);
    });
  },
);
