/**
 * Find/Replace focus parity:
 * - Opening with Cmd/Ctrl+F focuses and selects the search input immediately
 *   (no timer delay, so typing right after the shortcut lands in the field).
 * - Pressing Cmd/Ctrl+F again while the dialog is open and focus is back in
 *   the document returns focus to the search input and selects its text.
 */
import {
  ensureLiveView,
  expect,
  forEachAdapter,
  openEditor,
} from "./parity-fixture";

const clickBodyText = async (page: import("@playwright/test").Page) => {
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

forEachAdapter(
  "Cmd/Ctrl+F focuses the search field immediately and again when already open",
  async (adapter, { page }) => {
    await openEditor(page, adapter, "sample.docx");
    await ensureLiveView(page);
    await clickBodyText(page);
    const beforeDoc = await page.evaluate(
      () => window.__folioParity?.getDocumentText() ?? "",
    );

    // First press: wait for dialog to mount, then type immediately (no 100ms delay).
    await page.keyboard.press("ControlOrMeta+f");
    const input = page
      .getByTestId("find-replace-dialog")
      .locator("input")
      .first();
    await expect(input).toBeVisible();
    await page.keyboard.type("first");
    await expect(input).toHaveValue("first");
    expect(
      await page.evaluate(() => window.__folioParity?.getDocumentText() ?? ""),
    ).toBe(beforeDoc);

    // Return caret to the document, then press Cmd/Ctrl+F again while open.
    await clickBodyText(page);
    await page.keyboard.press("ControlOrMeta+f");
    await page.keyboard.type("second");
    await expect(input).toHaveValue("second");
    expect(
      await page.evaluate(() => window.__folioParity?.getDocumentText() ?? ""),
    ).toBe(beforeDoc);
  },
);

forEachAdapter(
  "re-pressing Cmd/Ctrl+F or Cmd/Ctrl+H without a selection keeps typed text and selects it",
  async (adapter, { page }) => {
    await openEditor(page, adapter, "sample.docx");
    await ensureLiveView(page);
    await clickBodyText(page);
    // Select a word ("Welcome") and open Find with that selection.
    await page.keyboard.press("Home");
    for (let i = 0; i < 7; i += 1)
      await page.keyboard.press("Shift+ArrowRight");
    await page.keyboard.press("ControlOrMeta+f");
    const input = page
      .getByTestId("find-replace-dialog")
      .locator("input")
      .first();
    await expect(input).toBeVisible();
    // Overwrite with "bar", then click back into the document (collapsed caret).
    await input.fill("bar");
    await clickBodyText(page);
    // Re-open with Cmd/Ctrl+F (no selection): must keep "bar" and select it.
    await page.keyboard.press("ControlOrMeta+f");
    await expect(input).toBeFocused();
    await expect(input).toHaveValue("bar");
    const selectedF = await input.evaluate((el: HTMLInputElement) =>
      el.value.slice(el.selectionStart ?? 0, el.selectionEnd ?? 0),
    );
    expect(selectedF).toBe("bar");

    // Same for Cmd/Ctrl+H (no selection): must keep "bar" and select it.
    await clickBodyText(page);
    await page.keyboard.press("ControlOrMeta+h");
    await expect(input).toBeFocused();
    await expect(input).toHaveValue("bar");
    const selectedH = await input.evaluate((el: HTMLInputElement) =>
      el.value.slice(el.selectionStart ?? 0, el.selectionEnd ?? 0),
    );
    expect(selectedH).toBe("bar");
  },
);
