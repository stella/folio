/**
 * Word-compatible Esc focus rule for toolbar menus in both adapters:
 * - Menu opened by mouse and closed with Esc: closes and returns focus to the
 *   document so typing continues where the caret was.
 * - Menu opened by keyboard from the toolbar and closed with Esc: closes and
 *   keeps focus on its trigger button.
 */
import type { Page } from "@playwright/test";

import {
  ensureLiveView,
  expect,
  forEachAdapter,
  openEditor,
} from "./parity-fixture";

const MENU_TRIGGER_SELECTOR =
  'button[aria-haspopup], button[aria-expanded], [role="combobox"]';
const OPEN_PANEL_SELECTOR =
  ".docx-color-picker__panel, .docx-popover__panel, .toolbar-dropdown__menu, .folio-default-popover-popup, .folio-default-menu-popup, .folio-default-select-popup";

const hasOpenMenu = async (page: Page) =>
  await page.evaluate((panelSel) => {
    if (
      document.querySelector(
        '[role="toolbar"] [aria-expanded="true"], .basic-toolbar [aria-expanded="true"]',
      )
    ) {
      return true;
    }
    return Array.from(document.querySelectorAll<HTMLElement>(panelSel)).some(
      (el) => el.getBoundingClientRect().height > 0,
    );
  }, OPEN_PANEL_SELECTOR);

const clickBodyText = async (page: Page) => {
  const pt = await page.evaluate(() => {
    const run = document.querySelector<HTMLElement>(
      ".layout-page .layout-run-text",
    );
    if (!run) return null;
    const r = run.getBoundingClientRect();
    return { x: r.left + Math.min(12, r.width / 2), y: r.top + r.height / 2 };
  });
  if (!pt) throw new TypeError("No painted body text found");
  await page.mouse.click(pt.x, pt.y);
};

const listVisibleToolbarMenus = async (page: Page) =>
  await page.evaluate((selector) => {
    const bars = Array.from(
      document.querySelectorAll<HTMLElement>(
        '[role="toolbar"], .basic-toolbar',
      ),
    );
    const seen = new Set<HTMLElement>();
    const labels: string[] = [];
    for (const bar of bars) {
      for (const btn of Array.from(
        bar.querySelectorAll<HTMLElement>(selector),
      )) {
        if (seen.has(btn) || btn.hasAttribute("disabled")) continue;
        seen.add(btn);
        const rect = btn.getBoundingClientRect();
        if (rect.width === 0 || rect.height === 0) continue;
        const label =
          btn.getAttribute("aria-label") ||
          btn.getAttribute("title") ||
          btn.getAttribute("data-testid") ||
          "";
        if (label) labels.push(label);
      }
    }
    return labels;
  }, MENU_TRIGGER_SELECTOR);

forEachAdapter(
  "Esc closes every toolbar menu and restores focus by open source (mouse -> document, keyboard -> trigger)",
  async (adapter, { page }) => {
    await page.setViewportSize({ width: 1400, height: 900 });
    await openEditor(page, adapter, "sample.docx");
    await ensureLiveView(page);
    await clickBodyText(page);

    const menus = await listVisibleToolbarMenus(page);
    expect(menus.length).toBeGreaterThanOrEqual(5);

    const seenLabels = new Map<string, number>();
    for (const label of menus) {
      const occ = seenLabels.get(label) ?? 0;
      seenLabels.set(label, occ + 1);
      const trigger = page
        .locator('[role="toolbar"], .basic-toolbar')
        .locator(MENU_TRIGGER_SELECTOR)
        .filter({
          hasNot: page.locator("[disabled]"),
        })
        .locator(
          `xpath=self::*[@aria-label="${label}" or @title="${label}" or @data-testid="${label}"]`,
        )
        .filter({ visible: true })
        .nth(occ);

      // 1. Mouse open -> Esc -> closes, focus returns to document at the same caret, typing arrives.
      await clickBodyText(page);
      const before = await page.evaluate(
        () => window.__folioParity?.getDocumentText() ?? "",
      );
      const caretBefore = await page.evaluate(() => {
        const c = document
          .querySelector("[data-folio-caret-rect]")
          ?.getBoundingClientRect();
        return c ? { left: Math.round(c.left), top: Math.round(c.top) } : null;
      });
      await trigger.click();
      await expect.poll(() => hasOpenMenu(page)).toBe(true);
      await page.keyboard.press("Escape");
      await expect.poll(() => hasOpenMenu(page)).toBe(false);
      if (caretBefore) {
        const caretAfter = await page.evaluate(() => {
          const c = document
            .querySelector("[data-folio-caret-rect]")
            ?.getBoundingClientRect();
          return c
            ? { left: Math.round(c.left), top: Math.round(c.top) }
            : null;
        });
        expect(caretAfter).toEqual(caretBefore);
      }
      await page.keyboard.type("Q");
      await expect
        .poll(() =>
          page.evaluate(() => window.__folioParity?.getDocumentText() ?? ""),
        )
        .not.toBe(before);
      await page.keyboard.press("Backspace");
      await expect
        .poll(() =>
          page.evaluate(() => window.__folioParity?.getDocumentText() ?? ""),
        )
        .toBe(before);

      // 2. Keyboard open -> Esc -> closes, focus stays on the trigger button.
      await trigger.focus();
      await page.keyboard.press("Enter");
      await expect.poll(() => hasOpenMenu(page)).toBe(true);
      await page.keyboard.press("Escape");
      await expect.poll(() => hasOpenMenu(page)).toBe(false);
      await expect(trigger).toBeFocused();
    }

    // Selection range (not only caret) is preserved after mouse-open -> Esc.
    await clickBodyText(page);
    await page.keyboard.press("Home");
    for (let i = 0; i < 7; i += 1)
      await page.keyboard.press("Shift+ArrowRight");
    await expect
      .poll(() =>
        page.evaluate(() => window.__folioParity?.getSelectedText() ?? ""),
      )
      .toHaveLength(7);
    const selectedBefore = await page.evaluate(
      () => window.__folioParity?.getSelectedText() ?? "",
    );
    const firstTrigger = page
      .locator('[role="toolbar"], .basic-toolbar')
      .locator(MENU_TRIGGER_SELECTOR)
      .filter({ visible: true })
      .first();
    await firstTrigger.click();
    await expect.poll(() => hasOpenMenu(page)).toBe(true);
    await page.keyboard.press("Escape");
    await expect.poll(() => hasOpenMenu(page)).toBe(false);
    expect(
      await page.evaluate(() => window.__folioParity?.getSelectedText() ?? ""),
    ).toBe(selectedBefore);
  },
);
