import { describe, expect, test } from "bun:test";

import { layoutDocument } from "../../layout-engine";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type {
  ParagraphFragment,
  TextBoxFragment,
} from "../../layout-engine/types";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphFormatting,
  ShapeContent,
} from "../../types/document";
import { toFlowBlocks } from "./toFlowBlocks";

const PAGE_SIZE = { w: 612, h: 792 };
const PAGE_MARGINS = { top: 72, right: 72, bottom: 72, left: 72 };
const CONTENT_WIDTH = PAGE_SIZE.w - PAGE_MARGINS.left - PAGE_MARGINS.right;

const textParagraph = (
  text: string,
  formatting?: ParagraphFormatting,
): Paragraph => ({
  type: "paragraph",
  ...(formatting ? { formatting } : {}),
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const inlineTextBoxContent = (text = "Box body"): ShapeContent => ({
  type: "shape",
  shape: {
    type: "shape",
    shapeType: "rect",
    size: { width: 1_905_000, height: 952_500 },
    wrap: { type: "inline" },
    textBody: {
      content: [textParagraph(text)],
    },
  },
});

const floatingTextBoxContent = (text = "Floating body"): ShapeContent => ({
  type: "shape",
  shape: {
    type: "shape",
    shapeType: "rect",
    size: { width: 1_905_000, height: 952_500 },
    wrap: { type: "square", wrapText: "bothSides" },
    position: {
      horizontal: { relativeTo: "column", posOffset: 0 },
      vertical: { relativeTo: "paragraph", posOffset: 0 },
    },
    textBody: {
      content: [textParagraph(text)],
    },
  },
});

const buildDoc = (content: BlockContent[]): Document => ({
  package: {
    document: { content },
  },
});

const layoutDoc = (content: BlockContent[]) => {
  const pmDoc = toProseDoc(buildDoc(content));
  const blocks = toFlowBlocks(pmDoc);
  const measures = measureBlocks(
    resolveEffectiveParagraphSpacingTree(blocks),
    CONTENT_WIDTH,
    NO_FIELD_VALUES,
  );
  const layout = layoutDocument(
    resolveEffectiveParagraphSpacingTree(blocks),
    measures,
    {
      pageSize: PAGE_SIZE,
      margins: PAGE_MARGINS,
    },
  );
  return { pmDoc, blocks, measures, layout };
};

describe("empty inline text-box host paragraphs", () => {
  test("bookmarked inline text box matches standalone vertical geometry while keeping paragraph identity and bookmarks", () => {
    withFakeTextMeasure(
      () => {
        const hostFormatting: ParagraphFormatting = {
          spaceBefore: 240,
          spaceAfter: 300,
          alignment: "center",
          indentLeft: 360,
        };
        const before = textParagraph("Before", { spaceAfter: 120 });
        const after = textParagraph("After", { spaceBefore: 120 });

        const standalone = layoutDoc([
          before,
          {
            type: "paragraph",
            paraId: "11111111",
            formatting: hostFormatting,
            content: [{ type: "run", content: [inlineTextBoxContent()] }],
          },
          after,
        ]);

        const bookmarked = layoutDoc([
          before,
          {
            type: "paragraph",
            paraId: "11111111",
            formatting: hostFormatting,
            content: [
              { type: "bookmarkStart", id: 1, name: "bm_inline_box" },
              { type: "run", content: [inlineTextBoxContent()] },
              { type: "bookmarkEnd", id: 1 },
            ],
          },
          after,
        ]);

        const hostBlock = bookmarked.blocks[1];
        expect(hostBlock?.kind).toBe("paragraph");
        if (hostBlock?.kind !== "paragraph") {
          return;
        }
        expect(hostBlock.paraId).toBe("11111111");
        expect(hostBlock.bookmarks).toEqual(["bm_inline_box"]);
        expect(hostBlock.pmStart).toBeDefined();
        expect(hostBlock.pmEnd).toBeDefined();
        expect(hostBlock.attrs?.suppressEmptyParagraphHeight).toBe(true);

        const hostMeasure = bookmarked.measures[1];
        expect(hostMeasure?.kind).toBe("paragraph");
        if (hostMeasure?.kind === "paragraph") {
          expect(hostMeasure.totalHeight).toBe(0);
        }

        const standaloneFragments = standalone.layout.pages[0]?.fragments ?? [];
        const bookmarkedFragments = bookmarked.layout.pages[0]?.fragments ?? [];

        const standaloneBox = standaloneFragments.find(
          (fragment): fragment is TextBoxFragment =>
            fragment.kind === "textBox",
        );
        const bookmarkedBox = bookmarkedFragments.find(
          (fragment): fragment is TextBoxFragment =>
            fragment.kind === "textBox",
        );
        expect(standaloneBox).toBeDefined();
        expect(bookmarkedBox).toBeDefined();
        expect(bookmarkedBox?.x).toBe(standaloneBox?.x);
        expect(bookmarkedBox?.y).toBe(standaloneBox?.y);

        const standaloneAfter = standaloneFragments.at(-1);
        const bookmarkedAfter = bookmarkedFragments.at(-1);
        expect(bookmarkedAfter?.y).toBe(standaloneAfter?.y);

        const hostFragment = bookmarkedFragments.find(
          (fragment): fragment is ParagraphFragment =>
            fragment.kind === "paragraph" && fragment.blockId === hostBlock.id,
        );
        expect(hostFragment?.height).toBe(0);
        expect(hostFragment?.paginationRole).toBe("empty-carrier");
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("suppresses phantom line when inline text box shares a paragraph with bookmarkEnd only or unpaired bookmarkStart", () => {
    withFakeTextMeasure(
      () => {
        const crossParagraphEnd = layoutDoc([
          {
            type: "paragraph",
            content: [
              { type: "bookmarkStart", id: 2, name: "bm_span" },
              { type: "run", content: [{ type: "text", text: "Lead" }] },
            ],
          },
          {
            type: "paragraph",
            paraId: "22222222",
            content: [
              { type: "run", content: [inlineTextBoxContent()] },
              { type: "bookmarkEnd", id: 2 },
            ],
          },
        ]);

        const endHost = crossParagraphEnd.blocks[1];
        expect(endHost?.kind).toBe("paragraph");
        if (endHost?.kind === "paragraph") {
          expect(endHost.paraId).toBe("22222222");
          expect(endHost.attrs?.suppressEmptyParagraphHeight).toBe(true);
        }
        const endHostMeasure = crossParagraphEnd.measures[1];
        if (endHostMeasure?.kind === "paragraph") {
          expect(endHostMeasure.totalHeight).toBe(0);
        }

        const unpairedStart = layoutDoc([
          {
            type: "paragraph",
            paraId: "33333333",
            content: [
              { type: "bookmarkStart", id: 3, name: "bm_unpaired" },
              { type: "run", content: [inlineTextBoxContent()] },
            ],
          },
        ]);

        const startHost = unpairedStart.blocks[0];
        expect(startHost?.kind).toBe("paragraph");
        if (startHost?.kind === "paragraph") {
          expect(startHost.paraId).toBe("33333333");
          expect(startHost.bookmarks).toEqual(["bm_unpaired"]);
          expect(startHost.attrs?.suppressEmptyParagraphHeight).toBe(true);
        }
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("preserves genuine blank lines before a standalone inline text box", () => {
    withFakeTextMeasure(
      () => {
        const result = layoutDoc([
          textParagraph("Before"),
          {
            type: "paragraph",
            paraId: "44444444",
            content: [
              { type: "bookmarkStart", id: 4, name: "bm_blank" },
              { type: "bookmarkEnd", id: 4 },
            ],
          },
          {
            type: "paragraph",
            content: [{ type: "run", content: [inlineTextBoxContent()] }],
          },
        ]);

        const blankBlock = result.blocks[1];
        expect(blankBlock?.kind).toBe("paragraph");
        if (blankBlock?.kind === "paragraph") {
          expect(
            blankBlock.attrs?.suppressEmptyParagraphHeight,
          ).toBeUndefined();
        }
        const blankMeasure = result.measures[1];
        expect(blankMeasure?.kind).toBe("paragraph");
        if (blankMeasure?.kind === "paragraph") {
          expect(blankMeasure.totalHeight).toBeGreaterThan(0);
        }
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("does not alter floating text-box hosts, mixed text paragraphs, or structural paragraphs", () => {
    withFakeTextMeasure(
      () => {
        const floatingHost = layoutDoc([
          {
            type: "paragraph",
            content: [
              { type: "bookmarkStart", id: 5, name: "bm_float" },
              { type: "run", content: [floatingTextBoxContent()] },
              { type: "bookmarkEnd", id: 5 },
            ],
          },
        ]);
        const floatingPara = floatingHost.blocks[0];
        expect(floatingPara?.kind).toBe("paragraph");
        if (floatingPara?.kind === "paragraph") {
          expect(
            floatingPara.attrs?.suppressEmptyParagraphHeight,
          ).toBeUndefined();
        }

        const mixedHost = layoutDoc([
          {
            type: "paragraph",
            content: [
              { type: "bookmarkStart", id: 6, name: "bm_mixed" },
              {
                type: "run",
                content: [
                  { type: "text", text: "Prefix " },
                  inlineTextBoxContent(),
                ],
              },
              { type: "bookmarkEnd", id: 6 },
            ],
          },
        ]);
        const mixedPara = mixedHost.blocks[0];
        expect(mixedPara?.kind).toBe("paragraph");
        if (mixedPara?.kind === "paragraph") {
          expect(mixedPara.attrs?.suppressEmptyParagraphHeight).toBeUndefined();
          expect(mixedPara.runs.length).toBeGreaterThan(0);
        }

        const borderedHost = layoutDoc([
          {
            type: "paragraph",
            formatting: {
              borders: {
                bottom: { style: "single", size: 6, color: { rgb: "000000" } },
              },
            },
            content: [
              { type: "bookmarkStart", id: 7, name: "bm_bordered" },
              { type: "run", content: [inlineTextBoxContent()] },
              { type: "bookmarkEnd", id: 7 },
            ],
          },
        ]);
        const borderedPara = borderedHost.blocks[0];
        expect(borderedPara?.kind).toBe("paragraph");
        if (borderedPara?.kind === "paragraph") {
          expect(
            borderedPara.attrs?.suppressEmptyParagraphHeight,
          ).toBeUndefined();
        }

        const pageBreakBeforeHost = layoutDoc([
          textParagraph("Page 1"),
          {
            type: "paragraph",
            formatting: { pageBreakBefore: true },
            content: [
              { type: "bookmarkStart", id: 8, name: "bm_pbb" },
              { type: "run", content: [inlineTextBoxContent()] },
              { type: "bookmarkEnd", id: 8 },
            ],
          },
        ]);
        const pbbPara = pageBreakBeforeHost.blocks[1];
        expect(pbbPara?.kind).toBe("paragraph");
        if (pbbPara?.kind === "paragraph") {
          expect(pbbPara.attrs?.suppressEmptyParagraphHeight).toBeUndefined();
        }
      },
      { charWidth: fixedCharWidth(5) },
    );
  });
});
