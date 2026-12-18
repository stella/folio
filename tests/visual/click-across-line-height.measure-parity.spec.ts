import { expect, type Page, test } from "@playwright/test";

import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";
import { ensureLiveView } from "../parity/parity-fixture";

declare global {
  var __folioPlayground:
    { getEditorRef: () => DocxEditorRef | null } | undefined;
}

// A line is clicked at many heights, on several lines.
test.setTimeout(120_000);

/** Lines of the first page to click, and how many heights to click each at. */
const LINES = 6;
const HEIGHTS = 12;
/** A click within a pixel of an edge can round into the adjacent line. */
const EDGE_PX = 1;

type Target = {
  readonly text: string;
  readonly x: number;
  readonly top: number;
  readonly bottom: number;
  readonly middle: number;
  /** The part of the line's height below the run's own box. */
  readonly below: number;
};

/** A point inside the widest run of each line, with the line's own height. */
const targets = (page: Page): Promise<Target[]> =>
  page.evaluate((count) => {
    const lines = document.querySelectorAll(
      ".layout-page-content .layout-line",
    );
    return [...lines]
      .flatMap((line) => {
        const runs = [
          ...line.querySelectorAll<HTMLElement>("span.layout-run-text"),
        ].filter((run) => run.dataset["pmStart"] !== undefined);
        const run = runs.toSorted(
          (left, right) =>
            right.getBoundingClientRect().width -
            left.getBoundingClientRect().width,
        )[0];
        if (run === undefined) return [];
        const box = run.getBoundingClientRect();
        const { top, bottom } = line.getBoundingClientRect();
        return [
          {
            text: run.textContent ?? "",
            x: box.x + box.width * 0.6,
            top,
            bottom,
            middle: box.y + box.height / 2,
            below: bottom - box.bottom,
          },
        ];
      })
      .filter(({ text }) => text.length > 10)
      .slice(0, count);
  }, LINES);

const clickAt = async (page: Page, x: number, y: number) => {
  await page.mouse.click(x, y);
  return page.evaluate(
    () =>
      globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView()
        ?.state.selection.from ?? null,
  );
};

for (const renderer of ["legacy", "display-list"]) {
  test(`a click lands on the same character at any height of a line (${renderer})`, async ({
    page,
  }) => {
    await page.goto(
      `/?session=canonical&file=sample.docx&pageRenderer=${renderer}`,
    );
    await page.waitForSelector(".layout-page");
    await page.evaluate(async () => {
      await document.fonts.ready;
    });
    await ensureLiveView(page);

    const lines = await targets(page);
    expect(lines).toHaveLength(LINES);
    // Some clicks have to miss the glyphs for their height to matter.
    expect(Math.max(...lines.map(({ below }) => below))).toBeGreaterThan(
      EDGE_PX,
    );
    const misses: string[] = [];
    for (const { text, x, top, bottom, middle } of lines) {
      const expected = await clickAt(page, x, middle);
      expect(expected).not.toBeNull();
      const reach = bottom - top - 2 * EDGE_PX;
      for (let step = 0; step < HEIGHTS; step += 1) {
        const y = top + EDGE_PX + (reach * step) / (HEIGHTS - 1);
        const landed = await clickAt(page, x, y);
        if (landed !== expected)
          misses.push(
            `"${text}" ${(y - top).toFixed(2)} px down: ${String(landed)}, not ${String(expected)}`,
          );
      }
    }
    expect(misses).toEqual([]);
  });
}
