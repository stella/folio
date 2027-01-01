import type { Page } from "@playwright/test";

import {
  ensureLiveView,
  expect,
  forEachAdapter,
  openEditor,
} from "./parity-fixture";

const HOST_FIELD = "host-search";

/** A host page whose own field opens by a key before the editor sees it. */
const addHostField = async (page: Page) =>
  await page.evaluate((id) => {
    const field = document.createElement("input");
    field.id = id;
    field.style.cssText = "position:fixed;top:0;right:0;z-index:2147483647";
    const opener = document.createElement("button");
    opener.id = `${id}-open`;
    opener.textContent = "Search";
    opener.style.cssText = "position:fixed;top:24px;right:0;z-index:2147483647";
    opener.addEventListener("click", () => field.focus());
    document.body.append(field, opener);
    window.addEventListener(
      "keydown",
      (event) => {
        if (!(event.metaKey || event.ctrlKey)) return;
        if (event.key !== "f" && event.key !== "j") return;
        event.preventDefault();
        field.focus();
      },
      true,
    );
  }, HOST_FIELD);

const documentText = async (page: Page) =>
  await page.evaluate(() => window.__folioParity?.getDocumentText());

const placeCaret = async (page: Page) => {
  await ensureLiveView(page);
  await page.locator(".layout-page").first().click();
  await page.evaluate(() => window.__folioParity?.selectFirstWord());
};

// The editor has a search of its own on F, and justifies on J.
for (const shortcut of ["Meta+f", "Control+f", "Meta+j", "Control+j"]) {
  forEachAdapter(
    `focus: a host field opened with ${shortcut} keeps what is typed next`,
    async (adapter, { page }) => {
      await openEditor(page, adapter);
      await addHostField(page);
      await placeCaret(page);
      const before = await documentText(page);

      await page.keyboard.press(shortcut);
      await page.keyboard.type("abc", { delay: 30 });

      await expect(page.locator(`#${HOST_FIELD}`)).toHaveValue("abc");
      expect(await documentText(page)).toBe(before);
    },
  );
}

forEachAdapter(
  "focus: a host field opened with its button keeps what is typed next",
  async (adapter, { page }) => {
    await openEditor(page, adapter);
    await addHostField(page);
    await placeCaret(page);
    const before = await documentText(page);

    await page.locator(`#${HOST_FIELD}-open`).click();
    await page.keyboard.type("abc", { delay: 30 });

    await expect(page.locator(`#${HOST_FIELD}`)).toHaveValue("abc");
    expect(await documentText(page)).toBe(before);
  },
);

forEachAdapter(
  "focus: typing straight after a click goes into the document",
  async (adapter, { page }) => {
    await openEditor(page, adapter);
    await addHostField(page);
    await placeCaret(page);
    await page.keyboard.press("ControlOrMeta+f");
    await expect(page.locator(`#${HOST_FIELD}`)).toBeFocused();

    await page.locator(".layout-page").first().click();
    await page.keyboard.type("xyzzy");

    await expect.poll(async () => await documentText(page)).toContain("xyzzy");
    await expect(page.locator(`#${HOST_FIELD}`)).toHaveValue("");
  },
);

const TOOLBAR_STEPS = {
  "a toolbar command": async (page: Page) =>
    await page.getByRole("button", { name: "Bold" }).first().click(),
  "a chosen color": async (page: Page) => {
    await page.getByRole("button", { name: "Font color" }).last().click();
    await page.getByLabel("Blue", { exact: true }).click();
  },
};

for (const [step, run] of Object.entries(TOOLBAR_STEPS)) {
  forEachAdapter(
    `focus: typing straight after ${step} goes into the document`,
    async (adapter, { page }) => {
      await openEditor(page, adapter);
      await addHostField(page);
      await placeCaret(page);
      await run(page);
      await page.keyboard.type("xyzzy");

      await expect
        .poll(async () => await documentText(page))
        .toContain("xyzzy");
      await expect(page.locator(`#${HOST_FIELD}`)).toHaveValue("");
    },
  );
}
