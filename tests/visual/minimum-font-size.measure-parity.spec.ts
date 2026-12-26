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
/** The browser rounds a font's ascent and descent to whole px at each size. */
const TOLERANCE_PX = 1.5;
const CLICKED_RUNS = 5;

type PaintedRun = {
  readonly text: string;
  readonly box: readonly [
    left: number,
    top: number,
    right: number,
    bottom: number,
  ];
};

/** Every run and list marker the page paints text for, with its glyphs' box. */
const paintedRuns = (page: Page): Promise<PaintedRun[]> =>
  page.evaluate(() =>
    [
      ...document.querySelectorAll(
        ".layout-page .layout-run-text, .layout-page .layout-list-marker",
      ),
    ].flatMap((run) => {
      const range = document.createRange();
      range.selectNodeContents(run);
      const { left, top, right, bottom } = range.getBoundingClientRect();
      return right > left
        ? [
            {
              text: run.textContent ?? "",
              box: [left, top, right, bottom] as const,
            },
          ]
        : [];
    }),
  );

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
      const moved = runs.flatMap(({ text, box }, index) => {
        const other = enforced[index]?.box ?? [];
        return box.every(
          (edge, side) =>
            Math.abs(edge - (other[side] ?? Number.NaN)) <= TOLERANCE_PX,
        )
          ? []
          : [`"${text}": ${box.join(", ")}, not ${other.join(", ")}`];
      });
      expect(moved).toEqual([]);

      const clicked = runs
        .filter(
          ({ text, box: [, top, , bottom] }) =>
            text.length > 10 && top > 200 && bottom < 850,
        )
        .slice(0, CLICKED_RUNS);
      expect(clicked).toHaveLength(CLICKED_RUNS);
      for (const { box } of clicked) {
        const [left, top, right, bottom] = box;
        const x = left + (right - left) * 0.6;
        const y = (top + bottom) / 2;
        const before = await clickAt(expected, x, y);
        const after = await clickAt(actual, x, y);
        expect(after.position).toBe(before.position);
        for (const side of ["x", "y", "height"] as const) {
          expect(
            Math.abs(
              (after.caret?.[side] ?? Number.NaN) -
                (before.caret?.[side] ?? Number.NaN),
            ),
          ).toBeLessThanOrEqual(TOLERANCE_PX);
        }
      }
    } finally {
      await plain.close();
      await enforcing.close();
    }
  });
}
