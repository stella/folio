import { describe, expect, test } from "bun:test";
/**
 * A `w:br w:type="column"` (§17.18.3) restarts the text after it in the next
 * column, wherever it sits in its paragraph. In a one-column section the next
 * column is on the next page.
 */
import type { Node as PMNode } from "prosemirror-model";

import { layoutDocument } from "../../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type {
  FlowBlock,
  Layout,
  LayoutOptions,
  PageMargins,
} from "../../layout-engine/types";
import { schema } from "../../prosemirror/schema";
import { toFlowBlocks } from "./toFlowBlocks";

const PAGE_SIZE = { w: 816, h: 1056 };
const MARGINS: PageMargins = { top: 96, right: 96, bottom: 96, left: 96 };
const CONTENT_WIDTH = PAGE_SIZE.w - MARGINS.left - MARGINS.right;
const TWO_COLUMNS = { count: 2, gap: 48 };
const COLUMN_WIDTH = (CONTENT_WIDTH - TWO_COLUMNS.gap) / 2;
/** 1 inch below the anchoring paragraph. */
const BOX_OFFSET_EMU = 914_400;
const BOX_OFFSET_PX = 96;

const text = (value: string) =>
  schema.node("paragraph", null, [schema.text(value)]);
const columnBreak = () => schema.node("hardBreak", { breakType: "column" });
const lineBreak = () => schema.node("hardBreak");
const fillers = (count: number) =>
  Array.from({ length: count }, (_, index) => text(`filler ${index}`));

type LaidOut = { blocks: FlowBlock[]; layout: Layout };

const layOut = (doc: PMNode, columns?: LayoutOptions["columns"]): LaidOut => {
  let laidOut: LaidOut | undefined;
  const width = columns ? COLUMN_WIDTH : CONTENT_WIDTH;
  withFakeTextMeasure(
    () => {
      const blocks = toFlowBlocks(doc);
      laidOut = {
        blocks,
        layout: layoutDocument(
          resolveEffectiveParagraphSpacingTree(blocks),
          measureBlocks(
            resolveEffectiveParagraphSpacingTree(blocks),
            width,
            NO_FIELD_VALUES,
          ),
          {
            pageSize: PAGE_SIZE,
            margins: MARGINS,
            ...(columns ? { columns } : {}),
          },
        ),
      };
    },
    { charWidth: fixedCharWidth(5) },
  );
  if (!laidOut) {
    throw new Error("Expected a layout");
  }
  return laidOut;
};

/** Page index, x and top of the paragraph fragment painting `value`. */
const placementOf = ({ blocks, layout }: LaidOut, value: string) => {
  const block = blocks.find(
    (candidate) =>
      candidate.kind === "paragraph" &&
      candidate.runs.some((run) => run.kind === "text" && run.text === value),
  );
  for (const [pageIndex, page] of layout.pages.entries()) {
    const fragment = page.fragments.find(
      (candidate) => candidate.blockId === block?.id,
    );
    if (fragment) {
      return { pageIndex, x: fragment.x, y: fragment.y };
    }
  }
  return undefined;
};

/** Lines a page holds when filled with one-line paragraphs. */
const linesPerPage = (() => {
  const { layout } = layOut(schema.node("doc", null, fillers(200)));
  return layout.pages[0]?.fragments.length ?? 0;
})();

describe("a column break inside a paragraph", () => {
  test("splits the paragraph around a column break block", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node(
          "paragraph",
          { indentFirstLine: 720, spaceBefore: 240, spaceAfter: 240 },
          [schema.text("lead"), columnBreak(), schema.text("tail")],
        ),
      ]),
    );

    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "columnBreak",
      "paragraph",
    ]);
    const [lead, , tail] = blocks;
    // The tail continues the paragraph: no first-line indent, no space
    // before; the lead hands its space after to the tail.
    expect(lead).toMatchObject({ runs: [{ kind: "text", text: "lead" }] });
    expect(tail).toMatchObject({ runs: [{ kind: "text", text: "tail" }] });
    if (lead?.kind !== "paragraph" || tail?.kind !== "paragraph") {
      throw new Error("Expected paragraph fragments");
    }
    expect(lead.attrs?.spacing?.after).toBeUndefined();
    expect(lead.attrs?.indent?.firstLine).toBeGreaterThan(0);
    expect(tail.attrs?.spacing?.before).toBeUndefined();
    expect(tail.attrs?.indent?.firstLine).toBeUndefined();
    expect(tail.attrs?.spacing?.after).toBeGreaterThan(0);
  });

  test("restarts the text after it at the top of the next column", () => {
    const laidOut = layOut(
      schema.node("doc", null, [
        text("title"),
        schema.node("paragraph", null, [
          schema.text("lead"),
          columnBreak(),
          schema.text("tail"),
        ]),
      ]),
      TWO_COLUMNS,
    );

    const lead = placementOf(laidOut, "lead");
    const tail = placementOf(laidOut, "tail");
    expect(lead).toMatchObject({ pageIndex: 0, x: MARGINS.left });
    expect(tail).toEqual({
      pageIndex: 0,
      x: MARGINS.left + COLUMN_WIDTH + TWO_COLUMNS.gap,
      y: MARGINS.top,
    });
  });

  test("starts the next page in a one-column section", () => {
    const laidOut = layOut(
      schema.node("doc", null, [
        schema.node("paragraph", null, [
          schema.text("lead"),
          columnBreak(),
          schema.text("tail"),
        ]),
      ]),
    );

    expect(placementOf(laidOut, "lead")?.pageIndex).toBe(0);
    expect(placementOf(laidOut, "tail")).toMatchObject({
      pageIndex: 1,
      y: MARGINS.top,
    });
  });

  test("counts after a page break that opens its paragraph on a full page", () => {
    const laidOut = layOut(
      schema.node("doc", null, [
        ...fillers(linesPerPage),
        schema.node("paragraph", null, [
          schema.node("pageBreakRun"),
          columnBreak(),
          schema.text("after both breaks"),
        ]),
      ]),
    );

    expect(placementOf(laidOut, "after both breaks")?.pageIndex).toBe(2);
  });

  test("still restarts the column when it opens its paragraph", () => {
    const laidOut = layOut(
      schema.node("doc", null, [
        text("title"),
        schema.node("paragraph", null, [columnBreak(), schema.text("tail")]),
      ]),
      TWO_COLUMNS,
    );

    expect(placementOf(laidOut, "tail")).toEqual({
      pageIndex: 0,
      x: MARGINS.left + COLUMN_WIDTH + TWO_COLUMNS.gap,
      y: MARGINS.top,
    });
  });

  test("leaves a text-wrapping break on the next line", () => {
    const laidOut = layOut(
      schema.node("doc", null, [
        schema.node("paragraph", null, [
          schema.text("lead"),
          lineBreak(),
          schema.text("tail"),
        ]),
      ]),
    );

    expect(laidOut.blocks.map((block) => block.kind)).toEqual(["paragraph"]);
    expect(laidOut.layout.pages).toHaveLength(1);
  });

  test("anchors a text box to the part of the paragraph that holds it", () => {
    const laidOut = layOut(
      schema.node("doc", null, [
        text("title"),
        schema.node("paragraph", null, [
          schema.text("lead"),
          schema.node("textBoxAnchor", { anchorId: "box" }),
          columnBreak(),
          schema.text("tail"),
        ]),
        schema.node(
          "textBox",
          {
            width: 120,
            height: 40,
            _docxAnchorId: "box",
            position: {
              vertical: { relativeTo: "paragraph", posOffset: BOX_OFFSET_EMU },
            },
          },
          [text("boxed")],
        ),
      ]),
      TWO_COLUMNS,
    );

    const lead = placementOf(laidOut, "lead");
    const box = laidOut.layout.pages[0]?.fragments.find(
      (fragment) => fragment.kind === "textBox",
    );
    expect(lead).toBeDefined();
    expect(box?.y).toBe((lead?.y ?? 0) + BOX_OFFSET_PX);
  });
});
