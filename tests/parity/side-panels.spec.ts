/**
 * Side-panel layout of both editor adapters: at each editor width,
 * with and without review content, the page, the document outline and the
 * comments occupy disjoint columns, each panel takes the presentation its
 * tier calls for, and the drawers open over the page and close again.
 *
 * The same oracle also runs against the VS Code bundle in
 * `packages/editor-web/tests/panel-layout.spec.ts`.
 */

import { expect } from "@playwright/test";
import type { Page } from "@playwright/test";

import { revealTool } from "../support/editorToolbar";
import {
  afterPanelDrawersDismissed,
  expectPanelDrawers,
  expectPanelsDoNotOverlap,
  PANEL_LAYOUT_CASES,
  readPanelState,
  waitForPanels,
} from "../support/panelLayoutAssertions";
import {
  buildPanelLayoutDocument,
  type PanelLayoutReview,
  type PanelLayoutSections,
} from "../support/panelLayoutDocument";
import {
  type AdapterFixture,
  ensureLiveView,
  forEachAdapter,
  openEditor,
} from "./parity-fixture";

const VIEWPORT_HEIGHT = 900;

const loadDocument = async (
  page: Page,
  adapter: AdapterFixture,
  review: PanelLayoutReview,
  sections: PanelLayoutSections = "portrait",
  toolbar: "row" | "overlay" = "row",
) => {
  const bytes = await buildPanelLayoutDocument(review, sections);
  await page.route("**/fixtures/panel-layout.docx", (route) =>
    route.fulfill({
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      body: Buffer.from(bytes),
    }),
  );
  await openEditor(page, adapter, `panel-layout.docx&toolbar=${toolbar}`);
  await page.evaluate(() => document.fonts.ready);
  await ensureLiveView(page);
  await waitForPanels(page, review);
};

for (const toolbar of ["row", "overlay"] as const)
  for (const { width, review, expected } of PANEL_LAYOUT_CASES) {
    forEachAdapter(
      `${String(width)}px, review ${review}, toolbar ${toolbar}: ${expected.tier} tier`,
      async (adapter, { page }) => {
        await page.setViewportSize({ width, height: VIEWPORT_HEIGHT });
        await loadDocument(page, adapter, review, "portrait", toolbar);

        expect(await readPanelState(page)).toEqual(expected);
        await expectPanelsDoNotOverlap(page, expected);
        if (review !== "none") {
          const count = page.getByTestId("toolbar-comments-count");
          await revealTool(page, count);
          await expect(count).toHaveText("1");
          await page.keyboard.press("Escape");
        }

        await expectPanelDrawers(page, expected);
        const afterDismissal = afterPanelDrawersDismissed(expected);
        expect(await readPanelState(page)).toEqual(afterDismissal);
        await expectPanelsDoNotOverlap(page, afterDismissal);
      },
    );
  }

/** The outline's muted texts and its rows, as coloured and as painted. */
const readOutlineColors = async (page: Page) => {
  const picture = await page.screenshot();
  return await page.evaluate(async (data) => {
    const image = new Image();
    image.src = `data:image/png;base64,${data}`;
    await image.decode();
    const canvas = new OffscreenCanvas(image.width, image.height);
    const context = canvas.getContext("2d");
    if (!context) throw new TypeError("No canvas to read the picture with");
    context.drawImage(image, 0, 0);
    const scale = image.width / innerWidth;
    const readPixel = (x: number, y: number) => [
      ...context.getImageData(x, y, 1, 1).data.slice(0, 3),
    ];
    // Free of text: a row's own start, and what stands before the header's texts.
    const behind = (element: Element) => {
      const box = element.getBoundingClientRect();
      const inset = element.matches(".folio-outline-item") ? 3 : -4;
      return readPixel(
        Math.round((box.left + inset) * scale),
        Math.round((box.top + box.height / 2) * scale),
      );
    };
    const luminance = (color: number[]) => {
      const [red = 0, green = 0, blue = 0] = color.map((value) => {
        const part = value / 255;
        return part <= 0.040_45
          ? part / 12.92
          : ((part + 0.055) / 1.055) ** 2.4;
      });
      return 0.2126 * red + 0.7152 * green + 0.0722 * blue;
    };
    const contrast = (element: Element) => {
      const ground = behind(element);
      context.fillStyle = `rgb(${ground.join()})`;
      context.fillRect(0, 0, 1, 1);
      context.fillStyle = getComputedStyle(element).color;
      context.fillRect(0, 0, 1, 1);
      const [low = 0, high = 0] = [
        luminance(readPixel(0, 0)),
        luminance(ground),
      ].toSorted((a, b) => a - b);
      return (high + 0.05) / (low + 0.05);
    };
    const rows = [...document.querySelectorAll(".folio-outline-item")];
    const isCurrent = (row: Element) =>
      row.classList.contains("folio-outline-item--active");
    return {
      contrasts: [
        ...document.querySelectorAll(
          ".folio-outline-title, .folio-outline :is(.folio-default-select-trigger, .folio-default-select)",
        ),
        ...rows,
      ].map(contrast),
      currentRows: rows.filter(isCurrent).map((row) => behind(row).join()),
      otherRows: rows
        .filter((row) => !isCurrent(row))
        .map((row) => behind(row).join()),
    };
  }, picture.toString("base64"));
};

forEachAdapter(
  "under a floating toolbar the outline stays readable on the canvas and marks the current heading in forced colors",
  async (adapter, { page }) => {
    await page.setViewportSize({ width: 1500, height: VIEWPORT_HEIGHT });
    await loadDocument(page, adapter, "none", "portrait", "overlay");
    await expect(page.locator(".folio-outline-item--active")).toHaveCount(1);
    for (const dark of [false, true]) {
      await page.evaluate((on) => {
        document.documentElement.classList.toggle("dark", on);
      }, dark);
      await expect(async () => {
        const { contrasts } = await readOutlineColors(page);
        expect(contrasts.length).toBeGreaterThan(3);
        expect(Math.min(...contrasts)).toBeGreaterThanOrEqual(4.5);
      }).toPass({ timeout: 5_000 });
    }
    await page.emulateMedia({ forcedColors: "active" });
    const { currentRows, otherRows } = await readOutlineColors(page);
    expect(currentRows).toHaveLength(1);
    expect(otherRows.length).toBeGreaterThan(0);
    expect(otherRows).not.toContain(currentRows[0]);
  },
);

for (const { name, toggle, visiblePart, content } of [
  {
    name: "comments drawer",
    toggle: "toolbar-comments-toggle",
    // The surface spans the document; this list is what the reader sees of it.
    visiblePart: '[data-folio-comments-surface="drawer"] [data-folio-scroll]',
    content: ":is(.docx-comment-card, .comment-card)",
  },
  {
    name: "outline",
    toggle: "toolbar-outline-toggle",
    // Its surface runs up behind the bar on purpose; only its content is held.
    visiblePart: null,
    content: '[data-folio-outline-surface="expanded"] .folio-outline-item',
  },
] as const) {
  forEachAdapter(
    `the opened ${name} fits below a floating toolbar`,
    async (adapter, { page }) => {
      await page.setViewportSize({ width: 800, height: VIEWPORT_HEIGHT });
      await loadDocument(
        page,
        adapter,
        "comment-and-changes",
        "portrait",
        "overlay",
      );
      const root = page.locator("[data-folio-scroll]").first();
      await root.evaluate((element) =>
        element.scrollTo({ top: 640, behavior: "instant" }),
      );
      const opener = page.getByTestId(toggle);
      await revealTool(page, opener);
      await opener.click();
      const first = page.locator(content).first();
      await expect(first).toBeVisible();
      const barBottom = await page
        .locator(".folio-toolbar-overlay")
        .evaluate((element) => element.getBoundingClientRect().bottom);
      const topOf = async (target: typeof first) =>
        await target.evaluate((element) => element.getBoundingClientRect().top);
      await expect.poll(() => topOf(first)).toBeGreaterThanOrEqual(barBottom);
      if (visiblePart === null) return;
      const list = page.locator(visiblePart);
      expect(await topOf(list)).toBeGreaterThanOrEqual(barBottom - 1);
      // However many comments it holds, it ends where the editor ends.
      const lowestEnd = await list.evaluate(
        (element) =>
          element.getBoundingClientRect().top +
          Number.parseFloat(getComputedStyle(element).maxHeight),
      );
      const editorEnd = await root.evaluate(
        (element) => element.getBoundingClientRect().top + element.clientHeight,
      );
      expect(lowestEnd).toBeLessThanOrEqual(editorEnd + 1);
    },
  );
}

forEachAdapter(
  "tracked changes alone leave comments closed",
  async (adapter, { page }) => {
    await page.setViewportSize({ width: 1500, height: VIEWPORT_HEIGHT });
    await loadDocument(page, adapter, "changes-only");
    const toggle = page.getByTestId("toolbar-comments-toggle");
    await revealTool(page, toggle);
    await expect(toggle).toHaveAttribute("aria-pressed", "false");
    await expect(page.getByTestId("toolbar-comments-count")).toHaveCount(0);
    expect(await readPanelState(page)).toEqual({
      tier: "wide",
      outline: "column",
      comments: "hidden",
    });
  },
);

forEachAdapter(
  "the widest page in mixed sections controls panel room",
  async (adapter, { page }) => {
    await page.setViewportSize({ width: 1400, height: VIEWPORT_HEIGHT });
    await loadDocument(
      page,
      adapter,
      "comment-and-changes",
      "landscape-then-portrait",
    );

    await expect
      .poll(() =>
        page
          .locator(".layout-page")
          .evaluateAll((pages) =>
            Math.max(
              ...pages.map((element) => element.getBoundingClientRect().width),
            ),
          ),
      )
      .toBeGreaterThan(1000);
    // The comments become a drawer before the outline gives up its rail.
    const expected = {
      tier: "narrow",
      outline: "rail",
      comments: "drawer",
    } as const;
    await expect.poll(() => readPanelState(page)).toEqual(expected);
    await expectPanelsDoNotOverlap(page, expected);
  },
);

forEachAdapter(
  "a dismissed comments drawer stays closed after the editor widens",
  async (adapter, { page }) => {
    await page.setViewportSize({ width: 800, height: VIEWPORT_HEIGHT });
    await loadDocument(page, adapter, "comment-and-changes");
    const toggle = page.getByTestId("toolbar-comments-toggle");
    await revealTool(page, toggle);
    await toggle.click();
    await expect(
      page.locator('[data-folio-comments-surface="drawer"]'),
    ).toBeVisible();
    await page.keyboard.press("Escape");
    await expect(
      page.locator('[data-folio-comments-surface="drawer"]'),
    ).toBeHidden();
    await page.setViewportSize({ width: 1500, height: VIEWPORT_HEIGHT });
    const expected = {
      tier: "wide",
      outline: "column",
      comments: "hidden",
    } as const;
    await expect.poll(() => readPanelState(page)).toEqual(expected);
    await expectPanelsDoNotOverlap(page, expected);
  },
);

forEachAdapter(
  "the outline column is keyboard navigable",
  async (adapter, { page }) => {
    await page.setViewportSize({ width: 1500, height: VIEWPORT_HEIGHT });
    await loadDocument(page, adapter, "none");
    const items = page.locator(
      '[data-folio-outline-surface="column"] .folio-outline-item',
    );
    await expect(items).toHaveCount(4);
    // One tab stop for the whole list.
    await expect(items.and(page.locator('[tabindex="0"]'))).toHaveCount(1);

    await items.first().focus();
    await page.keyboard.press("ArrowDown");
    await expect(items.nth(1)).toBeFocused();
    await page.keyboard.press("End");
    await expect(items.nth(3)).toBeFocused();
    await page.keyboard.press("Enter");
    await expect(items.nth(3)).toHaveAttribute("aria-current", "true");
    // The jump scrolled the document to the heading.
    await expect
      .poll(() =>
        page
          .locator("[data-folio-scroll]")
          .evaluate((element) => element.scrollTop),
      )
      .toBeGreaterThan(0);
  },
);

forEachAdapter(
  "toggling the comments column re-centres the page",
  async (adapter, { page }) => {
    await page.setViewportSize({ width: 1500, height: VIEWPORT_HEIGHT });
    await loadDocument(page, adapter, "comment-and-changes");
    const toggle = page.getByTestId("toolbar-comments-toggle");
    await revealTool(page, toggle);
    await expect(toggle).toHaveAttribute("aria-pressed", "true");

    await toggle.click();
    await revealTool(page, toggle);
    await expect(toggle).toHaveAttribute("aria-pressed", "false");
    const closed = {
      tier: "wide",
      outline: "column",
      comments: "hidden",
    } as const;
    expect(await readPanelState(page)).toEqual(closed);
    await expectPanelsDoNotOverlap(page, closed);

    const scroll = page.locator("[data-folio-scroll]");
    await scroll.evaluate((element) => {
      element.scrollTop = 640;
    });
    const position = () =>
      scroll.evaluate(async (element) => {
        // Read after the observer frame and the adapter's resulting render.
        await new Promise<void>((resolve) =>
          requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
        );
        return element.scrollTop;
      });
    const before = await position();
    expect(before).toBeGreaterThan(0);

    await revealTool(page, toggle);
    await toggle.click();
    await revealTool(page, toggle);
    await expect(toggle).toHaveAttribute("aria-pressed", "true");
    await page.keyboard.press("Escape");
    const reopened = {
      tier: "wide",
      outline: "column",
      comments: "column",
    } as const;
    expect(await readPanelState(page)).toEqual(reopened);
    await expectPanelsDoNotOverlap(page, reopened);
    expect(await position()).toBe(before);
    await page.setViewportSize({ width: 1100, height: VIEWPORT_HEIGHT });
    await expect
      .poll(() => readPanelState(page))
      .toMatchObject({ tier: "narrow" });
    expect(await position()).toBe(before);
  },
);
