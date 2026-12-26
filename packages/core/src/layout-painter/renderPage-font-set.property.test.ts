/**
 * Painting measures text of its own (a tab's leader is as long as its tab), so
 * a face that loads can change a page whose layout came out the same. Painted
 * again in the new font set, the pages on screen equal a painting into an
 * empty container; painted again in the same one, nothing is touched.
 */
import { panic } from "better-result";
import {
  afterAll,
  beforeAll,
  expect,
  setDefaultTimeout,
  spyOn,
  test,
} from "bun:test";
import * as fc from "fast-check";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { clearAllCaches } from "../layout-engine/measure/cache";
import {
  installCanvasMeasureProvider,
  resetCanvasContext,
} from "../layout-engine/measure/measureContainer";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../layout-engine/measure/measureParagraph";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";
import type {
  HeaderFooterContent,
  Page,
  ParagraphBlock,
} from "../layout-engine/types";
import type { BlockLookup } from "./index";
import { renderPages } from "./renderPage";

setDefaultTimeout(propertyTestTimeout(20_000));

const BODY_WIDTH_PX = 600;
const TEXT_CHAR_PX = 6;
const TEXT_FONT = "Folio Text";
const LEADER_FONT = "Folio Leader";
const FIRST_FONT_SET = "fallback";

/** What a character of the leader's font measures in the present font set. */
let leaderCharPx = TEXT_CHAR_PX;

let releaseDom = () => {};
let restoreCanvas = () => {};
const measureProvider = getMeasureProvider();

beforeAll(() => {
  releaseDom = acquireHarnessDom();
  const context = {
    font: "",
    fontKerning: "auto",
    measureText(this: { font: string }, text: string) {
      const charPx = this.font.includes(LEADER_FONT)
        ? leaderCharPx
        : TEXT_CHAR_PX;
      return {
        width: text.length * charPx,
        actualBoundingBoxAscent: 8,
        actualBoundingBoxDescent: 2,
      };
    },
  };
  const getContext = spyOn(
    HTMLCanvasElement.prototype,
    "getContext",
    // SAFETY: measuring reads the members above and no others.
  ).mockImplementation(() => context as unknown as null);
  restoreCanvas = () => getContext.mockRestore();
  resetCanvasContext();
  installCanvasMeasureProvider();
});

afterAll(() => {
  restoreCanvas();
  setMeasureProvider(measureProvider);
  resetCanvasContext();
  clearAllCaches();
  releaseDom();
});

const leaderParagraph = fc.record({
  title: fc.constantFrom("Scope", "Terms and notices", "Annex"),
  leader: fc.constantFrom("dot", "hyphen", "underscore", "middleDot", "heavy"),
  // The line's end, or a stop with room after it.
  stop: fc.constantFrom(
    { val: "end" as const, pos: BODY_WIDTH_PX * 15 },
    { val: "start" as const, pos: 400 * 15 },
  ),
});
type LeaderParagraph =
  typeof leaderParagraph extends fc.Arbitrary<infer T> ? T : never;

const paragraphBlock = (
  id: string,
  { title, leader, stop }: LeaderParagraph,
): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [
    { kind: "text", text: title, fontFamily: TEXT_FONT, fontSize: 11 },
    { kind: "tab", fontFamily: LEADER_FONT, fontSize: 11 },
    { kind: "text", text: "7", fontFamily: TEXT_FONT, fontSize: 11 },
  ],
  attrs: { tabs: [{ ...stop, leader }] },
});

const measure = (block: ParagraphBlock) =>
  measureParagraph(block, BODY_WIDTH_PX, { fieldValues: NO_FIELD_VALUES });

type PaintCase = {
  bodies: LeaderParagraph[];
  header: LeaderParagraph | undefined;
  footer: LeaderParagraph | undefined;
};

const furniture = (
  id: string,
  paragraph: LeaderParagraph,
): HeaderFooterContent => {
  const block = paragraphBlock(id, paragraph);
  const measured = measure(block);
  return {
    blocks: [block],
    measures: [measured],
    height: measured.totalHeight,
  };
};

/** Lays the case out in the present font set and paints it. */
const paint = (
  container: HTMLElement,
  { bodies, header, footer }: PaintCase,
  fontSet: string,
): void => {
  const blockLookup: BlockLookup = new Map();
  const pages = bodies.map((paragraph, index): Page => {
    const blockId = `body-${index}`;
    const block = paragraphBlock(blockId, paragraph);
    const measured = measure(block);
    blockLookup.set(blockId, { block, measure: measured });
    return {
      number: index + 1,
      logicalNumber: index + 1,
      fragments: [
        {
          kind: "paragraph",
          blockId,
          x: 72,
          y: 72,
          width: BODY_WIDTH_PX,
          height: measured.totalHeight,
          fromLine: 0,
          toLine: measured.lines.length,
        },
      ],
      margins: { top: 72, right: 72, bottom: 72, left: 72 },
      size: { w: BODY_WIDTH_PX + 144, h: 1056 },
    };
  });
  renderPages(pages, container, {
    blockLookup,
    fontSet,
    ...(header && { headerContent: furniture("header", header) }),
    ...(footer && { footerContent: furniture("footer", footer) }),
  });
};

const paintCase = fc.record({
  bodies: fc.array(leaderParagraph, { minLength: 8, maxLength: 10 }),
  header: fc.option(leaderParagraph, { nil: undefined }),
  footer: fc.option(leaderParagraph, { nil: undefined }),
});

test("a page painted before a font loads equals one painted after", async () => {
  await assertProperty(
    fc.property(
      paintCase,
      fc.integer({ min: 2, max: 9 }),
      fc.integer({ min: 2, max: 9 }),
      (paintedCase, beforePx, afterPx) => {
        leaderCharPx = beforePx;
        clearAllCaches();
        const container = document.createElement("div");
        paint(container, paintedCase, FIRST_FONT_SET);
        const leaders = container.querySelectorAll(".layout-run-tab > span");
        if (leaders.length === 0) panic("Expected painted leaders");

        const createElement = spyOn(document, "createElement");
        try {
          paint(container, paintedCase, FIRST_FONT_SET);
          expect(
            createElement.mock.calls.filter(([tag]) => tag !== "canvas"),
          ).toEqual([]);
        } finally {
          createElement.mockRestore();
        }

        leaderCharPx = afterPx;
        clearAllCaches();
        const shells = [...container.children];
        paint(container, paintedCase, "loaded");
        const fresh = document.createElement("div");
        paint(fresh, paintedCase, "loaded");
        expect(container.innerHTML).toBe(fresh.innerHTML);
        // Repainted in place: the shells of all pages stay.
        expect(
          [...container.children].every((shell, i) => shell === shells[i]),
        ).toBe(true);
      },
    ),
    { id: "a page painted before a font loads equals one painted after" },
  );
});
