/**
 * The toolbar over the document (`toolbarPlacement: "overlay"`), in both
 * adapters: what the reader works on is never beneath it, and the page around
 * it still takes the pointer.
 */
import type { Page } from "@playwright/test";

import {
  ensureLiveView,
  expect,
  forEachAdapter,
  openEditor,
} from "./parity-fixture";
import type { AdapterFixture } from "./parity-fixture";

const LONG_DOCUMENT = "performance-1500-paragraphs.docx";
const CARET = "[data-folio-caret-rect]";
const FRAME = ".folio-toolbar-overlay";

const openOverlay = async (page: Page, adapter: AdapterFixture) => {
  await page.setViewportSize({ width: 1280, height: 700 });
  await page.emulateMedia({ reducedMotion: "reduce" });
  await openEditor(page, adapter, `${LONG_DOCUMENT}&toolbar=overlay`);
  await ensureLiveView(page);
  await expect(page.locator(FRAME)).toBeVisible();
};

const scrollTo = async (page: Page, top: number) =>
  await page
    .locator("[data-folio-scroll]")
    .evaluate(
      (root, to) => root.scrollTo({ top: to, behavior: "instant" }),
      top,
    );

const scrollTop = async (page: Page) =>
  await page.locator("[data-folio-scroll]").evaluate((root) => root.scrollTop);

/** Clear of the toolbar above and of the root's edge below. */
const expectUncovered = async (page: Page, selector: string) => {
  await expect(async () => {
    const seen = await page.evaluate(
      ([target, frame]) => {
        const box = document
          .querySelector(target ?? "")
          ?.getBoundingClientRect();
        const toolbar = document
          .querySelector(frame ?? "")
          ?.getBoundingClientRect();
        const root = document
          .querySelector("[data-folio-scroll]")
          ?.getBoundingClientRect();
        if (!box || !toolbar || !root) return null;
        return {
          belowToolbar: box.top - toolbar.bottom,
          aboveEdge: root.bottom - box.bottom,
        };
      },
      [selector, FRAME],
    );
    expect(seen?.belowToolbar).toBeGreaterThanOrEqual(0);
    expect(seen?.aboveEdge).toBeGreaterThanOrEqual(0);
  }).toPass({ timeout: 5_000 });
};

/** Put the caret in a line in the middle of the view. */
const clickIntoText = async (page: Page) => {
  const box = await page.locator("[data-folio-scroll]").boundingBox();
  if (!box) throw new TypeError("The scroll root is missing");
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
  await expect(page.locator(CARET).first()).toBeAttached();
};

forEachAdapter(
  "a floating toolbar never covers the caret the arrow keys move up",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    await clickIntoText(page);
    const before = await scrollTop(page);
    for (let step = 0; step < 30; step++) await page.keyboard.press("ArrowUp");
    expect(await scrollTop(page)).toBeLessThan(before);
    await expectUncovered(page, CARET);
  },
);

forEachAdapter(
  "search steps back to a match without covering it",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await clickIntoText(page);
    await page.keyboard.press("ControlOrMeta+f");
    const query = page
      .getByTestId("find-replace-dialog")
      .locator("input")
      .first();
    await query.fill("paragraph 4");
    for (let step = 0; step < 12; step++) await query.press("Enter");
    await expectUncovered(page, '[data-find-match-index][data-current="true"]');
    for (let step = 0; step < 6; step++) await query.press("Shift+Enter");
    await expectUncovered(page, '[data-find-match-index][data-current="true"]');
  },
);

forEachAdapter(
  "the spacing around the floating toolbar belongs to the page",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    const hits = await page.evaluate((selector) => {
      const frame = document.querySelector(selector);
      const root = document.querySelector("[data-folio-scroll]");
      if (!frame || !root) return null;
      const { left, right, top, bottom } = frame.getBoundingClientRect();
      const inRoot = (x: number, y: number) =>
        root.contains(document.elementFromPoint(x, y));
      const center = (left + right) / 2;
      return {
        above: inRoot(center, top + 3),
        below: inRoot(center, bottom - 3),
        bar: inRoot(center, (top + bottom) / 2),
      };
    }, FRAME);
    expect(hits).toEqual({ above: true, below: true, bar: false });
    const before = await scrollTop(page);
    const frame = await page.locator(FRAME).boundingBox();
    if (!frame) throw new TypeError("The toolbar is missing");
    await page.mouse.move(frame.x + frame.width / 2, frame.y + 3);
    await page.mouse.wheel(0, 300);
    await expect.poll(() => scrollTop(page)).toBeGreaterThan(before);
  },
);
