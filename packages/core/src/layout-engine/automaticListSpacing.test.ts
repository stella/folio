import { describe, expect, test } from "bun:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { layoutDocument } from "./index";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import type { LayoutOptions, ParagraphBlock, ParagraphMeasure } from "./types";

const layoutOptions: LayoutOptions = {
  pageSize: { w: 600, h: 1200 },
  margins: { top: 0, right: 0, bottom: 0, left: 0 },
  pageGap: 20,
};

const paragraphMeasure: ParagraphMeasure = {
  kind: "paragraph",
  lines: [
    {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 0,
      width: 100,
      ascent: 14,
      descent: 4,
      lineHeight: 18,
    },
  ],
  totalHeight: 18,
};

type NumberedParagraphOptions = {
  id: string;
  numId: number;
  ilvl?: number;
  automaticSpacing?: { before?: boolean; after?: boolean };
};

const numberedParagraph = ({
  id,
  numId,
  ilvl = 0,
  automaticSpacing,
}: NumberedParagraphOptions): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text: id }],
  attrs: {
    spacing: { before: 18, after: 18 },
    ...(automaticSpacing ? { automaticSpacing } : {}),
    numPr: paragraphNumberingReference({ numId, ilvl }),
    listNumbering: { numId, ilvl },
  },
});

describe("automatic numbered-list spacing", () => {
  test("drops automatic before-space only at document start", () => {
    const documentStart: ParagraphBlock = {
      kind: "paragraph",
      id: "document-start",
      runs: [{ kind: "text", text: "document-start" }],
      attrs: {
        spacing: { before: 18 },
        automaticSpacing: { before: true },
      },
    };
    const later: ParagraphBlock = {
      ...documentStart,
      id: "later",
      runs: [{ kind: "text", text: "later" }],
    };
    const authored: ParagraphBlock = {
      ...documentStart,
      id: "authored",
      attrs: { spacing: { before: 18 } },
    };
    const withTopMargin = {
      ...layoutOptions,
      margins: { ...layoutOptions.margins, top: 50 },
    };

    const startLayout = layoutDocument(
      resolveEffectiveParagraphSpacingTree([documentStart]),
      [paragraphMeasure],
      withTopMargin,
    );
    const laterLayout = layoutDocument(
      resolveEffectiveParagraphSpacingTree([
        { ...numberedParagraph({ id: "prior", numId: 4 }), attrs: {} },
        later,
      ]),
      [paragraphMeasure, paragraphMeasure],
      withTopMargin,
    );
    const authoredLayout = layoutDocument(
      resolveEffectiveParagraphSpacingTree([authored]),
      [paragraphMeasure],
      withTopMargin,
    );
    const headerInsetLayout = layoutDocument(
      resolveEffectiveParagraphSpacingTree([documentStart]),
      [paragraphMeasure],
      {
        ...withTopMargin,
        firstPageMargins: { ...withTopMargin.margins, top: 70 },
      },
    );

    expect(startLayout.pages.at(0)?.fragments.at(0)?.y).toBe(50);
    expect(laterLayout.pages.at(0)?.fragments.map(({ y }) => y)).toEqual([
      50, 86,
    ]);
    expect(authoredLayout.pages.at(0)?.fragments.at(0)?.y).toBe(68);
    expect(headerInsetLayout.pages.at(0)?.fragments.at(0)?.y).toBe(88);
    expect(documentStart.attrs?.spacing).toEqual({ before: 18 });
  });

  test("suppresses automatic spacing inside one sequence", () => {
    const first = numberedParagraph({
      id: "first",
      numId: 4,
      automaticSpacing: { after: true },
    });
    const second = numberedParagraph({
      id: "second",
      numId: 4,
      automaticSpacing: { before: true },
    });

    const layout = layoutDocument(
      resolveEffectiveParagraphSpacingTree([first, second]),
      [paragraphMeasure, paragraphMeasure],
      layoutOptions,
    );

    expect(layout.pages.at(0)?.fragments.map(({ y }) => y)).toEqual([18, 36]);
    expect(first.attrs?.spacing).toEqual({ before: 18, after: 18 });
    expect(second.attrs?.spacing).toEqual({ before: 18, after: 18 });
  });

  test("automatic gaps stay outside a list through nesting and outdenting", () => {
    const blocks = [0, 1, 2, 1, 0].map((ilvl, index) =>
      numberedParagraph({
        id: String(index),
        numId: 4,
        ilvl,
        automaticSpacing: { before: index > 0, after: true },
      }),
    );
    const layout = layoutDocument(
      resolveEffectiveParagraphSpacingTree(blocks),
      blocks.map(() => paragraphMeasure),
      layoutOptions,
    );

    expect(layout.pages.at(0)?.fragments.map(({ y }) => y)).toEqual([
      18, 36, 54, 72, 90,
    ]);
  });

  test("keeps automatic spacing at a sequence boundary", () => {
    const first = numberedParagraph({
      id: "first",
      numId: 4,
      automaticSpacing: { after: true },
    });
    const second = numberedParagraph({
      id: "second",
      numId: 5,
      automaticSpacing: { before: true },
    });

    layoutDocument(
      resolveEffectiveParagraphSpacingTree([first, second]),
      [paragraphMeasure, paragraphMeasure],
      layoutOptions,
    );

    expect(first.attrs?.spacing).toEqual({ before: 18, after: 18 });
    expect(second.attrs?.spacing).toEqual({ before: 18, after: 18 });
  });

  test("keeps explicit spacing inside one sequence", () => {
    const first = numberedParagraph({ id: "first", numId: 4 });
    const second = numberedParagraph({ id: "second", numId: 4 });

    layoutDocument(
      resolveEffectiveParagraphSpacingTree([first, second]),
      [paragraphMeasure, paragraphMeasure],
      layoutOptions,
    );

    expect(first.attrs?.spacing).toEqual({ before: 18, after: 18 });
    expect(second.attrs?.spacing).toEqual({ before: 18, after: 18 });
  });
});
