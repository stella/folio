import { describe, expect, test } from "bun:test";
/**
 * Top and bottom margins (`w:pgMar`, §17.6.11), or the header and footer that
 * push them, may together reach past the page height. The margins stay as they
 * are and the body keeps one point below its top margin, so each page holds
 * one line and the document still lays out.
 */

import { layoutDocument } from "./index";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import type {
  FlowBlock,
  Layout,
  Measure,
  PageMargins,
  ParagraphBlock,
  ParagraphMeasure,
} from "./types";

const PAGE_SIZE = { w: 600, h: 800 };
const MARGINS: PageMargins = { top: 50, right: 50, bottom: 50, left: 50 };
const LINE_HEIGHT = 40;

const paragraph = (
  id: string,
  lineCount = 1,
): [ParagraphBlock, ParagraphMeasure] => [
  {
    kind: "paragraph",
    id,
    pmStart: 0,
    pmEnd: 0,
    runs: [{ kind: "text", text: id }],
  },
  {
    kind: "paragraph",
    lines: Array.from({ length: lineCount }, () => ({
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 0,
      width: 100,
      ascent: 30,
      descent: 10,
      lineHeight: LINE_HEIGHT,
    })),
    totalHeight: LINE_HEIGHT * lineCount,
  },
];

const layOut = (
  entries: readonly [FlowBlock, Measure][],
  margins: PageMargins,
  finalMargins = margins,
): Layout =>
  layoutDocument(
    resolveEffectiveParagraphSpacingTree(entries.map(([block]) => block)),
    entries.map(([, measure]) => measure),
    {
      pageSize: PAGE_SIZE,
      margins,
      finalPageSize: PAGE_SIZE,
      finalMargins,
    },
  );

/** Each page's body fragments as [block id, first line, line count, y]. */
const placements = (layout: Layout) =>
  layout.pages.map((page) =>
    page.fragments.map((fragment) =>
      fragment.kind === "paragraph"
        ? [
            fragment.blockId,
            fragment.fromLine,
            fragment.toLine - fragment.fromLine,
            fragment.y,
          ]
        : [fragment.kind],
    ),
  );

describe("body column floor", () => {
  test("margins taller than the page keep their size and one line a page", () => {
    const margins = { ...MARGINS, top: 500, bottom: 400 };
    const layout = layOut(
      [paragraph("a"), paragraph("b"), paragraph("c")],
      margins,
    );

    expect(
      layout.pages.map((page) => [page.margins.top, page.margins.bottom]),
    ).toEqual([
      [500, 400],
      [500, 400],
      [500, 400],
    ]);
    expect(placements(layout)).toEqual([
      [["a", 0, 1, 500]],
      [["b", 0, 1, 500]],
      [["c", 0, 1, 500]],
    ]);
  });

  test("a paragraph splits one line a page", () => {
    const layout = layOut([paragraph("a", 3)], {
      ...MARGINS,
      top: 790,
      bottom: 100,
    });

    expect(placements(layout)).toEqual([
      [["a", 0, 1, 790]],
      [["a", 1, 1, 790]],
      [["a", 2, 1, 790]],
    ]);
  });

  test("a later section whose margins pass the page still lays out", () => {
    // A section break carries the section it ends; the last section's
    // margins are the final ones.
    const tall = { ...MARGINS, top: 600, bottom: 600 };
    const layout = layOut(
      [
        paragraph("a"),
        [
          {
            kind: "sectionBreak",
            id: "break",
            type: "nextPage",
            pageSize: PAGE_SIZE,
            margins: MARGINS,
          },
          { kind: "sectionBreak" },
        ],
        paragraph("b"),
        paragraph("c"),
      ],
      MARGINS,
      tall,
    );

    expect(placements(layout)).toEqual([
      [["a", 0, 1, 50]],
      [["b", 0, 1, 600]],
      [["c", 0, 1, 600]],
    ]);
  });

  test("margins that leave a body keep its full height", () => {
    const layout = layOut(
      [paragraph("a"), paragraph("b"), paragraph("c")],
      MARGINS,
    );

    expect(placements(layout)).toEqual([
      [
        ["a", 0, 1, 50],
        ["b", 0, 1, 90],
        ["c", 0, 1, 130],
      ],
    ]);
  });
});
