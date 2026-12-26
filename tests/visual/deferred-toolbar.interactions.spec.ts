/**
 * The toolbar loads after the document. Its room is taken from the first
 * paint, the formatting keys work without it, and a load that failed says so
 * in the same room and can be tried again.
 */

import { expect, type Page, type Route, test } from "@playwright/test";

const TOOLBAR_FILE = /\/assets\/DocxEditorToolbar-[^/]+\.js$/u;
const MOD = process.platform === "darwin" ? "Meta" : "Control";

const toolbar = (page: Page) =>
  page.locator('[role="toolbar"][data-folio-toolbar="true"]');
const paragraph = (page: Page) =>
  page.locator(".layout-page-content .layout-paragraph").first();

const openDocument = async (page: Page, width: number) => {
  await page.setViewportSize({ width, height: 900 });
  await page.goto("/?session=canonical");
  await expect(page.locator(".layout-page").first()).toBeVisible();
};

/** Where the document's scroll area begins: below the toolbar's room. */
const documentTop = (page: Page) =>
  page
    .locator("[data-folio-scroll]")
    .evaluate((element) => element.getBoundingClientRect().top);

const paragraphAlignment = (page: Page) =>
  page.evaluate(
    () =>
      globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView()
        ?.state.selection.$from.parent.attrs["alignment"],
  );

const isSelectionBold = (page: Page) =>
  page.evaluate(() => {
    const state = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView()?.state;
    const bold = state?.schema.marks["bold"];
    if (!state || !bold) return null;
    const { from, to } = state.selection;
    return from < to && state.doc.rangeHasMark(from, to, bold);
  });

test("before the toolbar arrives the keys format, and its arrival moves nothing", async ({
  page,
}) => {
  const held: Route[] = [];
  await page.route(TOOLBAR_FILE, (route) => {
    held.push(route);
  });
  await openDocument(page, 1280);
  await expect.poll(() => held.length).toBe(1);
  await expect(toolbar(page)).toHaveCount(0);
  const top = await documentTop(page);
  await paragraph(page).click();
  await page.keyboard.type("The parties agree");
  await page.keyboard.press(`${MOD}+e`);
  await expect.poll(() => paragraphAlignment(page)).toBe("center");
  await page.keyboard.press(`${MOD}+l`);
  await expect.poll(() => paragraphAlignment(page)).toBe("left");

  for (const route of held) await route.continue();
  await expect(toolbar(page)).toBeVisible();
  expect(await documentTop(page)).toBe(top);
  // One owner of the keys: with the bar there, one press is still one edit. A
  // second owner would take the bold away again.
  await page.keyboard.press("Shift+ArrowLeft");
  await page.keyboard.press(`${MOD}+b`);
  await expect.poll(() => isSelectionBold(page)).toBe(true);
});

type PaintedBar = { height: number; crowded: string[] };

declare global {
  var __folioPaintedBars: PaintedBar[] | undefined;
}

/** Keep how the bar stands after each painted frame, from its first one on. */
const recordPaintedBars = () => {
  const painted: PaintedBar[] = [];
  globalThis.__folioPaintedBars = painted;
  const { port1, port2 } = new MessageChannel();
  port1.onmessage = () => {
    const bar = document.querySelector('[role="toolbar"][data-folio-toolbar]');
    if (bar) {
      const room = bar.getBoundingClientRect();
      painted.push({
        height: room.height,
        crowded: [...bar.querySelectorAll("button")]
          .filter((button) => {
            const box = button.getBoundingClientRect();
            return (
              box.left < room.left ||
              box.right > room.right ||
              box.top < room.top ||
              box.bottom > room.bottom
            );
          })
          .map((button) => button.getAttribute("aria-label") ?? ""),
      });
    }
    requestAnimationFrame(afterPaint);
  };
  const afterPaint = () => port2.postMessage(null);
  requestAnimationFrame(afterPaint);
};

for (const width of [320, 1280])
  test(`at ${width}px the arriving toolbar is one row that fits, in every frame`, async ({
    page,
  }) => {
    await page.addInitScript(recordPaintedBars);
    const held: Route[] = [];
    await page.route(TOOLBAR_FILE, (route) => {
      held.push(route);
    });
    await openDocument(page, width);
    await expect.poll(() => held.length).toBe(1);
    const top = await documentTop(page);
    for (const route of held) await route.continue();
    await expect(toolbar(page)).toBeVisible();
    await expect
      .poll(() => page.evaluate(() => globalThis.__folioPaintedBars?.length))
      .toBeGreaterThan(30);
    const painted = await page.evaluate(() => globalThis.__folioPaintedBars);
    // Every painted bar looks the same: 44 px high, with all its buttons inside.
    expect(new Set(painted?.map((bar) => JSON.stringify(bar)))).toEqual(
      new Set([JSON.stringify({ height: 44, crowded: [] })]),
    );
    expect(await documentTop(page)).toBe(top);
  });

for (const width of [320, 1280]) {
  test(`a toolbar that did not load says so and can be loaded again at ${width}px`, async ({
    page,
  }) => {
    let attempts = 0;
    let isOffline = true;
    await page.route(TOOLBAR_FILE, async (route) => {
      attempts += 1;
      if (isOffline) await route.abort();
      else await route.continue();
    });
    await openDocument(page, width);
    const alert = page
      .getByRole("alert")
      .filter({ hasText: "The toolbar did not load." });
    await expect(alert).toBeVisible();
    const top = await documentTop(page);
    // The document stays usable.
    await paragraph(page).click();
    await page.keyboard.type("Agreed");
    await expect(paragraph(page)).toContainText("Agreed");

    const retry = page.getByRole("button", { name: "Try Again" });
    const before = attempts;
    await retry.focus();
    await page.keyboard.press("Enter");
    await expect.poll(() => attempts).toBeGreaterThan(before);
    await expect(alert).toBeVisible();
    await expect(retry).toBeFocused();

    isOffline = false;
    await page.keyboard.press("Enter");
    await expect(toolbar(page)).toBeVisible();
    await expect(alert).toHaveCount(0);
    expect(await documentTop(page)).toBe(top);
    await page.keyboard.type("!");
    await expect(paragraph(page)).toContainText("Agreed!");
  });
}
