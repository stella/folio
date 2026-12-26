import { expect, type Locator, type Page } from "@playwright/test";

type TrackingMode = "Editing" | "Suggesting";

/** React names the mode in a picker at the end of the bar; Vue presses a
 *  toggle in it. */
const trackingPicker = (page: Page): Locator =>
  page.getByRole("combobox", { name: /^Editing mode/u });
const trackingToggle = (page: Page): Locator =>
  page.getByRole("button", { name: "Toggle Track Changes", exact: true });

const hasPicker = async (page: Page): Promise<boolean> => {
  const picker = trackingPicker(page);
  await expect(picker.or(trackingToggle(page)).first()).toBeVisible();
  return (await picker.count()) > 0;
};

export const expectTrackingMode = async (
  page: Page,
  mode: TrackingMode,
): Promise<void> => {
  if (await hasPicker(page)) {
    await expect(trackingPicker(page)).toHaveAccessibleName(
      `Editing mode: ${mode}`,
    );
    return;
  }
  await expect(trackingToggle(page)).toHaveAttribute(
    "aria-pressed",
    String(mode === "Suggesting"),
  );
};

export const chooseTrackingMode = async (
  page: Page,
  mode: TrackingMode,
): Promise<void> => {
  if (await hasPicker(page)) {
    await trackingPicker(page).click();
    await page.getByRole("option", { name: mode, exact: true }).click();
  } else {
    await trackingToggle(page).click();
  }
  await expectTrackingMode(page, mode);
};

/** Open the "…" popup where `tool` stands in it instead of in React's bar. */
export const revealTool = async (page: Page, tool: Locator): Promise<void> => {
  // A press in the popup closes it; until it is gone its tools still show.
  await expect(page.locator("[data-closed]").filter({ has: tool })).toHaveCount(
    0,
  );
  if (await tool.isVisible()) return;
  await page.getByRole("button", { name: "More formatting" }).click();
  await expect(tool).toBeVisible();
};

/** Choose how React's toolbar shows tracked changes, from `All Markup`. */
export const chooseMarkupView = async (
  page: Page,
  view: string,
): Promise<void> => {
  const picker = page.getByRole("combobox").filter({ hasText: "All Markup" });
  await revealTool(page, picker);
  await picker.click();
  await page.getByRole("option", { name: view, exact: true }).click();
  await page.keyboard.press("Escape");
};
