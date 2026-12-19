import { describe, expect, test } from "bun:test";

import { layoutDocument } from "./index";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import { FOOTNOTE_SEPARATOR_HEIGHT } from "./types";
import type {
  ParagraphBlock,
  ParagraphFragment,
  ParagraphMeasure,
  TextRun,
} from "./types";

// A body line keeps its whole box above the page's note area, and that area
// opens with the separator band above its first note (§17.11.23). The lines
// that fit there stay; the rest go on the next page.

const LINE = 23;
const NOTE = 30;
const NOTE_AREA = NOTE + FOOTNOTE_SEPARATOR_HEIGHT;
const NOTE_LINES = 10;

const line = (run: number) => ({
  fromRun: run,
  fromChar: 0,
  toRun: run,
  toChar: 0,
  width: 100,
  ascent: 16,
  descent: 4,
  lineHeight: LINE,
});

/** A paragraph whose first line carries the reference to note 7. */
const noteParagraph = (): {
  block: ParagraphBlock;
  measure: ParagraphMeasure;
} => {
  const runs: TextRun[] = [
    { kind: "text", text: "1", pmStart: 101, pmEnd: 102, footnoteRefId: 7 },
    { kind: "text", text: "body", pmStart: 102, pmEnd: 106 },
  ];
  return {
    block: {
      kind: "paragraph",
      id: "notes",
      runs,
      attrs: { widowControl: false },
      pmStart: 100,
      pmEnd: 200,
    },
    measure: {
      kind: "paragraph",
      lines: Array.from({ length: NOTE_LINES }, (_, index) =>
        line(index === 0 ? 0 : 1),
      ),
      totalHeight: LINE * NOTE_LINES,
    },
  };
};

const leadParagraph = (
  lineCount: number,
): { block: ParagraphBlock; measure: ParagraphMeasure } => ({
  block: {
    kind: "paragraph",
    id: "lead",
    runs: [{ kind: "text", text: "lead", pmStart: 1, pmEnd: 5 }],
    attrs: { widowControl: false },
    pmStart: 0,
    pmEnd: 50,
  },
  measure: {
    kind: "paragraph",
    lines: Array.from({ length: lineCount }, () => line(0)),
    totalHeight: LINE * lineCount,
  },
});

const layOut = (pageHeight: number, leadLines: number) => {
  const parts = [
    ...(leadLines > 0 ? [leadParagraph(leadLines)] : []),
    noteParagraph(),
  ];
  return layoutDocument(
    resolveEffectiveParagraphSpacingTree(parts.map(({ block }) => block)),
    parts.map(({ measure }) => measure),
    {
      pageSize: { w: 600, h: pageHeight },
      margins: { top: 0, right: 0, bottom: 0, left: 0 },
      pageGap: 0,
      footnoteHeightById: new Map([[7, NOTE]]),
    },
  );
};

/** Lines of the note paragraph on the first page, and where they start. */
const firstPagePart = (layout: ReturnType<typeof layOut>) => {
  const fragment = layout.pages[0]?.fragments.find(
    (candidate): candidate is ParagraphFragment =>
      candidate.kind === "paragraph" && candidate.blockId === "notes",
  );
  return fragment
    ? { lines: fragment.toLine - fragment.fromLine, y: fragment.y }
    : undefined;
};

describe("a body line above the note area", () => {
  test("fits its whole box above the separator at the top of the page", () => {
    for (let pageHeight = NOTE_AREA + LINE; pageHeight <= 320; pageHeight++) {
      const layout = layOut(pageHeight, 0);
      const expected = Math.min(
        NOTE_LINES,
        Math.floor((pageHeight - NOTE_AREA) / LINE),
      );

      expect({ pageHeight, part: firstPagePart(layout) }).toEqual({
        pageHeight,
        part: { lines: expected, y: 0 },
      });
      expect({
        pageHeight,
        reserved: layout.pages[0]?.footnoteReservedHeight,
      }).toEqual({ pageHeight, reserved: NOTE_AREA });
    }
  });

  test("keeps the lines that fit below other text and moves only the rest", () => {
    const leadHeight = 2 * LINE;
    for (let pageHeight = 4 * LINE; pageHeight <= 360; pageHeight++) {
      const layout = layOut(pageHeight, 2);
      const room = Math.floor((pageHeight - leadHeight - NOTE_AREA) / LINE);
      const expected =
        room >= 1
          ? { lines: Math.min(NOTE_LINES, room), y: leadHeight }
          : undefined;

      expect({ pageHeight, part: firstPagePart(layout) }).toEqual({
        pageHeight,
        part: expected,
      });
    }
  });
});
