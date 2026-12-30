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

/**
 * The panels on screen and what stands first in them begin below a floating
 * toolbar, wherever the document is scrolled to.
 */
const expectPanelsBelowToolbar = async (page: Page) => {
  const scroll = page.locator("[data-folio-scroll]");
  for (const top of [0, 640]) {
    await scroll.evaluate(
      (root, to) => root.scrollTo({ top: to, behavior: "instant" }),
      top,
    );
    await expect(async () => {
      const gaps = await page.evaluate(() => {
        const bar = document
          .querySelector(".folio-toolbar-overlay")
          ?.getBoundingClientRect();
        if (!bar) return null;
        // A drawer is a surface of its own; a column's and the outline's
        // surface may run up behind the bar, their content may not.
        const drawers = '[data-folio-comments-surface="drawer"]';
        const outline =
          "[data-folio-outline-surface] :is(button, .folio-outline-item)";
        return [...document.querySelectorAll(`${drawers}, ${outline}`)]
          .map((element) => element.getBoundingClientRect())
          .filter(({ width, height }) => width > 0 && height > 0)
          .map(({ top: start }) => start - bar.bottom);
      });
      expect(gaps).not.toBeNull();
      expect(Math.min(0, ...(gaps ?? []))).toBeGreaterThanOrEqual(-1);
    }).toPass({ timeout: 4_000 });
  }
  await scroll.evaluate((root) =>
    root.scrollTo({ top: 0, behavior: "instant" }),
  );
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
        if (toolbar === "overlay") await expectPanelsBelowToolbar(page);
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
