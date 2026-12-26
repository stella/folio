import { type Browser, expect, type Page, test } from "@playwright/test";

import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";
import { ensureLiveView } from "../parity/parity-fixture";
import { PLAYGROUND_HOSTS } from "../parity/playgroundHosts";

declare global {
  var __folioPlayground:
    { getEditorRef: () => DocxEditorRef | null } | undefined;
}

/** Above every body size of the document, so each line is affected. */
const MINIMUM_PX = 24;
/** Layout keeps positions in 1/64 px, and a box adds up several. */
const POSITION_PX = 0.1;
/** What a glyph's advance may round to another way at another size. */
const ADVANCE_PX = 1 / 64;
const CLICKED_RUNS = 5;

type PaintedRun = {
  readonly text: string;
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  /** The painted line the run is on: its order on the page and its box. */
  readonly line: number;
  readonly lineTop: number;
  readonly lineBottom: number;
  /** How much larger than its document size the line's text is laid out. */
  readonly scale: number;
};

/**
 * Every run and list marker the page paints text for, with its glyphs' box.
 * With `lineZooms`, each line is first enlarged by the browser itself and its
 * boxes are given in the px it has without that.
 */
const paintedRuns = (
  page: Page,
  lineZooms?: readonly number[],
): Promise<PaintedRun[]> =>
  page.evaluate((zooms) => {
    const lines = [
      ...document.querySelectorAll<HTMLElement>(".layout-page .layout-line"),
    ].filter((line) => !line.parentElement?.closest(".layout-line"));
    return lines.flatMap((line, index) => {
      const authored = line.getAttribute("style") ?? "";
      const heightPx = line.getBoundingClientRect().height;
      const zoom = zooms?.[index] ?? 1;
      if (zoom !== 1) {
        line.style.width = "max-content";
        line.style.setProperty("zoom", String(zoom));
      }
      const box = line.getBoundingClientRect();
      const unit = box.height > 0 ? heightPx / box.height : 1;
      const runs = [
        ...line.querySelectorAll(".layout-run-text, .layout-list-marker"),
      ].flatMap((run) => {
        const range = document.createRange();
        range.selectNodeContents(run);
        const { left, top, right, bottom } = range.getBoundingClientRect();
        return right > left
          ? [
              {
                text: run.textContent ?? "",
                left,
                top: box.top + (top - box.top) * unit,
                right,
                bottom: box.top + (bottom - box.top) * unit,
                line: index,
                lineTop: box.top,
                lineBottom: box.top + heightPx,
                scale: Number(line.dataset["textScale"] ?? 1),
              },
            ]
          : [];
      });
      line.setAttribute("style", authored);
      return runs;
    });
  }, lineZooms);

/** Where a click at a point puts the selection, and the caret it shows. */
const clickAt = async (page: Page, x: number, y: number) => {
  await page.mouse.click(x, y);
  const caret = page.getByTestId("caret").first();
  await expect(caret).toBeVisible();
  return {
    position: await page.evaluate(
      () =>
        globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView()
          ?.state.selection.from ?? null,
    ),
    caret: await caret.boundingBox(),
  };
};

const openIn = async (browser: Browser, url: string): Promise<Page> => {
  const page = await browser.newPage({
    viewport: { width: 1280, height: 900 },
    deviceScaleFactor: 2,
  });
  await page.goto(new URL(url, PLAYGROUND_HOSTS.react).href);
  await page.waitForSelector(".layout-page .layout-line");
  await page.evaluate(async () => {
    await document.fonts.ready;
  });
  await ensureLiveView(page);
  return page;
};

for (const renderer of ["legacy", "display-list"]) {
  test(`text keeps its place and size under a browser minimum (${renderer})`, async ({
    playwright,
  }) => {
    test.setTimeout(90_000);
    const url = `/?session=canonical&file=docx-editor-demo.docx&pageRenderer=${renderer}`;
    const plain = await playwright.chromium.launch();
    const enforcing = await playwright.chromium.launch({
      args: [`--blink-settings=minimumFontSize=${MINIMUM_PX}`],
    });
    try {
      const expected = await openIn(plain, url);
      const actual = await openIn(enforcing, url);
      // The setting reached the browser: other text is raised to it.
      expect(
        await actual.evaluate(() => {
          const probe = document.createElement("span");
          probe.style.cssText = "font-size:8px;line-height:normal";
          probe.textContent = "x";
          document.body.append(probe);
          const { height } = probe.getBoundingClientRect();
          probe.remove();
          return height;
        }),
      ).toBeGreaterThan(MINIMUM_PX);
      expect(await expected.locator("[data-text-scale]").count()).toBe(0);

      const runs = await paintedRuns(expected);
      const enforced = await paintedRuns(actual);
      expect(runs.length).toBeGreaterThan(50);
      expect(enforced.map(({ text }) => text)).toEqual(
        runs.map(({ text }) => text),
      );
      // A font's ascent, descent and leading are whole px at the size the
      // browser lays text out at, so text magnified and scaled back stands
      // where the browser's own zoom puts it, not where the small size rounds
      // to. Lines and advances do not depend on that rounding.
      const scales: number[] = [];
      for (const { line, scale } of enforced) scales[line] = scale;
      expect(Math.max(...enforced.map(({ scale }) => scale))).toBeGreaterThan(
        1,
      );
      const zoomed = await paintedRuns(
        expected,
        Array.from(scales, (scale) => scale ?? 1),
      );
      const moved = enforced.flatMap((run, index) => {
        const small = runs[index];
        const large = zoomed[index];
        if (!small || !large) return [`"${run.text}" is not painted`];
        const advancePx = POSITION_PX + run.text.length * ADVANCE_PX;
        const checks = [
          ["line top", run.lineTop, small.lineTop, POSITION_PX],
          ["line bottom", run.lineBottom, small.lineBottom, POSITION_PX],
          ["left", run.left, small.left, 1],
          [
            "advance",
            run.right - run.left,
            small.right - small.left,
            advancePx,
          ],
          [
            "text top",
            run.top - run.lineTop,
            large.top - large.lineTop,
            POSITION_PX,
          ],
          [
            "text bottom",
            run.bottom - run.lineTop,
            large.bottom - large.lineTop,
            POSITION_PX,
          ],
        ] as const;
        return checks.flatMap(([name, painted, reference, tolerance]) =>
          Math.abs(painted - reference) <= tolerance
            ? []
            : [`"${run.text}" ${name}: ${reference}, not ${painted}`],
        );
      });
      expect(moved).toEqual([]);

      const clicked = runs.flatMap((run, index) => {
        const other = enforced[index];
        return other &&
          run.text.length > 10 &&
          run.top > 200 &&
          run.bottom < 850
          ? [{ run, other }]
          : [];
      });
      expect(clicked.length).toBeGreaterThanOrEqual(CLICKED_RUNS);
      for (const { run, other } of clicked.slice(0, CLICKED_RUNS)) {
        const x = run.left + (run.right - run.left) * 0.6;
        const y = (run.top + run.bottom) / 2;
        const before = await clickAt(expected, x, y);
        const after = await clickAt(actual, x, y);
        expect(after.position).toBe(before.position);
        expect(
          Math.abs((after.caret?.x ?? Number.NaN) - (before.caret?.x ?? 0)),
        ).toBeLessThanOrEqual(1);
        // Each caret stands beside the text its own page paints.
        for (const [caret, painted] of [
          [before.caret, run],
          [after.caret, other],
        ] as const) {
          const middle = (caret?.y ?? Number.NaN) + (caret?.height ?? 0) / 2;
          expect(middle).toBeGreaterThan(painted.top);
          expect(middle).toBeLessThan(painted.bottom);
        }
      }
    } finally {
      await plain.close();
      await enforcing.close();
    }
  });
}
