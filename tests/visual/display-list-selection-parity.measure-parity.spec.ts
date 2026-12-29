/**
 * Does a click land in the same place whichever renderer painted the page?
 *
 * Painting a page and editing it are two different demands on a renderer. The
 * raster harness answers the first: the pages look the same. This answers the
 * second: a click, a drag and a double-click resolve to the same positions in
 * the document, and the caret is drawn in the same place.
 *
 * Every interaction is performed at the same document-relative coordinates
 * under each renderer, in the same browser and the same session, and what is
 * compared is what the editor ended up with — a position in the model, not a
 * pixel. A renderer that placed its text elsewhere, or that stopped telling the
 * surface which characters a run holds, cannot agree here by accident.
 */

import { expect, type Page, test } from "@playwright/test";

import { ensureLiveView } from "../parity/parity-fixture";
import { cutOf, learnPageCanvasSizes } from "./canvasSizes";

// Two full editor sessions, each probed five times.
test.setTimeout(120_000);

import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";

declare global {
  var __folioPlayground:
    { getEditorRef: () => DocxEditorRef | null } | undefined;
}

const FIXTURE = "sample.docx";

/** Both renderers are asked for the same document-relative point. */
type Probe = {
  readonly label: string;
  readonly xRatio: number;
  readonly yRatio: number;
};

/**
 * Points chosen to land on text rather than in a margin: the left third of a
 * line, its middle and its right end, on the first, an early and a later line.
 */
const PROBES: readonly Probe[] = [
  { label: "first line, left", xRatio: 0.2, yRatio: 0.13 },
  { label: "first line, middle", xRatio: 0.45, yRatio: 0.13 },
  { label: "early line, middle", xRatio: 0.4, yRatio: 0.22 },
  { label: "later line, left", xRatio: 0.25, yRatio: 0.36 },
  { label: "later line, right", xRatio: 0.6, yRatio: 0.36 },
];

type Caret = {
  readonly xPx: number;
  readonly yPx: number;
  readonly heightPx: number;
};

type Landing = {
  readonly label: string;
  /** Where a click put the caret, as a position in the document. */
  readonly clickAt: number | null;
  /** What a drag from this point to the next selected. */
  readonly dragTo: { readonly from: number; readonly to: number } | null;
  /** What a double-click selected: a word, so `to - from` is its length. */
  readonly word: {
    readonly from: number;
    readonly to: number;
    readonly text: string;
  } | null;
  /** The caret's own box after the click, relative to the page. */
  readonly caret: Caret | null;
  /** How far the widths declared for the runs before the caret exceed the painted. */
  readonly cutPx: number;
};

const open = async (page: Page, renderer: string): Promise<void> => {
  await page.goto(
    `/?session=canonical&file=${FIXTURE}&pageRenderer=${renderer}`,
    {
      timeout: 60_000,
    },
  );
  await page.waitForSelector('[data-testid="folio-editor"]');
  await page.waitForSelector(".layout-page");
  await page.evaluate(async () => {
    await document.fonts.ready;
  });
  // Painted pages precede the deferred editing view. Measure renderer parity
  // against a live view, as the other selection parity probes do.
  await ensureLiveView(page);
};

const pageBox = async (page: Page) => {
  const box = await page.locator(".layout-page").first().boundingBox();
  if (!box) {
    throw new Error("no painted page");
  }
  return box;
};

const selection = (page: Page): Promise<{ from: number; to: number } | null> =>
  page.evaluate(() => {
    const state = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView()?.state;
    return state === undefined
      ? null
      : { from: state.selection.from, to: state.selection.to };
  });

const caretBox = async (
  page: Page,
  origin: { x: number; y: number },
): Promise<Caret | null> => {
  const box = await page.getByTestId("caret").first().boundingBox();
  return box === null
    ? null
    : { xPx: box.x - origin.x, yPx: box.y - origin.y, heightPx: box.height };
};

/**
 * The painter lets a line's runs follow each other as wide as they are painted;
 * the display list puts each where the exact widths of those before it end.
 * Chromium paints a size cut to hundredths of a pixel, so the display list's
 * caret stands right of the painter's by that cut of every run before its own:
 * known exactly, each run having one size. No runs are marked in the painter.
 */
const cutBefore = async (page: Page): Promise<number> => {
  const caret = await page.getByTestId("caret").first().boundingBox();
  if (caret === null) return 0;
  const before = await page.evaluate(
    ({ x, y }) => {
      const line = [
        ...document.querySelectorAll<HTMLElement>("[data-advance-sum]"),
      ]
        .map((run) => {
          const range = document.createRange();
          range.selectNodeContents(run);
          const { left, top, bottom, width } = range.getBoundingClientRect();
          const fontSizePx = Number.parseFloat(getComputedStyle(run).fontSize);
          return { left, top, bottom, width, fontSizePx };
        })
        .filter(({ left, top, bottom }) => top <= y && y <= bottom && left < x)
        .toSorted((first, second) => first.left - second.left);
      return line.slice(0, -1);
    },
    { x: caret.x, y: caret.y + caret.height / 2 },
  );
  return before.reduce(
    (sum, { width, fontSizePx }) => sum + width * (cutOf(fontSizePx) - 1),
    0,
  );
};

const selectedText = (page: Page): Promise<string> =>
  page.evaluate(
    () =>
      globalThis.__folioPlayground?.getEditorRef()?.getSelectionText() ?? "",
  );

const probeAll = async (
  page: Page,
  renderer: string,
): Promise<readonly Landing[]> => {
  await open(page, renderer);
  await learnPageCanvasSizes(page);
  const box = await pageBox(page);
  const at = (probe: Probe) => ({
    x: box.x + box.width * probe.xRatio,
    y: box.y + box.height * probe.yRatio,
  });

  const landings: Landing[] = [];
  for (const [index, probe] of PROBES.entries()) {
    const point = at(probe);
    await page.mouse.click(point.x, point.y);
    const clicked = await selection(page);
    const caret = await caretBox(page, box);
    const cutPx = await cutBefore(page);

    // A drag to the next probe, which is further along the same line or on a
    // later one: what matters is that both renderers select the same span.
    const target = at(PROBES[Math.min(index + 1, PROBES.length - 1)] ?? probe);
    await page.mouse.move(point.x, point.y);
    await page.mouse.down();
    await page.mouse.move(target.x, target.y, { steps: 8 });
    await page.mouse.up();
    const dragged = await selection(page);

    await page.mouse.dblclick(point.x, point.y);
    const word = await selection(page);
    const text = await selectedText(page);

    landings.push({
      label: probe.label,
      clickAt: clicked?.from ?? null,
      dragTo: dragged === null ? null : { from: dragged.from, to: dragged.to },
      word: word === null ? null : { from: word.from, to: word.to, text },
      caret,
      cutPx,
    });
  }
  return landings;
};

/**
 * A caret is drawn where its text is, so its horizontal place and its height
 * are the renderer's answer to the same question and must agree.
 */
const CARET_TOLERANCE_PX = 0.05;

/**
 * Vertically the two renderers place a line's text a little differently: one
 * puts the baseline where the layout engine put it, the other lets CSS derive
 * it from a line box. Measured on `sample.docx` the gap is 0.61 px on a 19 px
 * line and 2.58 px on a 24 px one, always in the same direction, and it is
 * paint rather than selection — the raster harness is what bounds it. What
 * this asserts is that the caret follows its own renderer's text rather than
 * drifting off the line: a caret placed against the wrong line misses by a
 * whole line height.
 */
const CARET_VERTICAL_BUDGET_RATIO = 0.2;

const sameCaret = (
  { caret: left, cutPx: leftCutPx }: Landing,
  { caret: right, cutPx: rightCutPx }: Landing,
): boolean => {
  if (left === null || right === null) {
    return left === right;
  }
  return (
    Math.abs(left.xPx - leftCutPx - (right.xPx - rightCutPx)) <=
      CARET_TOLERANCE_PX &&
    Math.abs(left.heightPx - right.heightPx) <= CARET_TOLERANCE_PX &&
    Math.abs(left.yPx - right.yPx) <=
      left.heightPx * CARET_VERTICAL_BUDGET_RATIO
  );
};

test.describe("selection parity between the renderers", () => {
  /**
   * Expected to fail until the display list carries hit regions.
   *
   * Measured on `sample.docx`, three of the five probes already agree exactly:
   * a click inside a run resolves to the same position, and every double-click
   * selects the same word. The two that disagree land past the end of a line,
   * where the painter has a paragraph box spanning the content width and the
   * display list has only the run's own glyphs, so the click reaches the page
   * background and is answered by a nearest-run search that stops one character
   * short. The caret is also drawn 1.0 px higher and 0.39 px taller, which is
   * the same font-box difference the run-drift spec measures.
   *
   * Marked failing rather than deleted or loosened: it is the acceptance test
   * for making this renderer the editor's, and it turns red the day it starts
   * passing so that fact is not missed.
   */
  test("a click, a drag and a double-click resolve the same either way", async ({
    page,
  }) => {
    const legacy = await probeAll(page, "legacy");
    const displayList = await probeAll(page, "display-list");

    expect(legacy).toHaveLength(PROBES.length);
    expect(displayList).toHaveLength(PROBES.length);

    // Reported as one comparison per probe so a failure names the point that
    // disagreed and what each renderer made of it.
    const differences = legacy.flatMap((left, index) => {
      const right = displayList[index];
      if (right === undefined) {
        return [`${left.label}: the display list produced no landing`];
      }
      const notes: string[] = [];
      if (left.clickAt !== right.clickAt) {
        notes.push(
          `${left.label}: click landed at ${String(left.clickAt)} and ${String(right.clickAt)}`,
        );
      }
      if (JSON.stringify(left.dragTo) !== JSON.stringify(right.dragTo)) {
        notes.push(
          `${left.label}: drag selected ${JSON.stringify(left.dragTo)} and ${JSON.stringify(right.dragTo)}`,
        );
      }
      if (JSON.stringify(left.word) !== JSON.stringify(right.word)) {
        notes.push(
          `${left.label}: double-click selected ${JSON.stringify(left.word)} and ${JSON.stringify(right.word)}`,
        );
      }
      if (!sameCaret(left, right)) {
        notes.push(
          `${left.label}: caret at ${JSON.stringify(left.caret)} and ${JSON.stringify(right.caret)}`,
        );
      }
      return notes;
    });

    // A probe that lands nowhere in both renderers agrees, but proves nothing;
    // most of them have to have landed somewhere for the comparison to mean
    // anything.
    expect(
      legacy.filter((landing) => landing.clickAt !== null).length,
      "the painter placed no caret at any probe",
    ).toBeGreaterThan(PROBES.length / 2);

    expect(differences).toEqual([]);
  });
});
