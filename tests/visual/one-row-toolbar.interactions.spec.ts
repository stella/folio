/**
 * The React toolbar is one row at every width: what has no room stands in the
 * "…" popup, the tracking mode stays at the end, and nothing is cut off,
 * scrolled sideways or drawn twice.
 */

import { expect, type Locator, type Page, test } from "@playwright/test";

import { createDocx } from "../../packages/core/src/docx/rezip";
import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import { evaluateCanonicalLoad } from "../parity/canonicalLoadEvaluation";
import {
  chooseMarkupView,
  chooseTrackingMode,
  expectTrackingMode,
  revealTool,
} from "../support/editorToolbar";

const WIDTHS = [320, 390, 512, 768, 1280] as const;
const LOCALES = ["en", "de", "ar"] as const;
const VIEWPORT_HEIGHT = 900;
/** A tap target on a phone. */
const MINIMUM_TARGET_PX = 28;

const toolbar = (page: Page): Locator =>
  page.locator('[role="toolbar"][data-folio-toolbar="true"]');

const open = async (page: Page, width: number, query = "") => {
  await page.setViewportSize({ width, height: VIEWPORT_HEIGHT });
  await page.goto(`/?session=canonical${query}`);
  await expect(toolbar(page)).toBeVisible();
  await expect(page.locator(".layout-page").first()).toBeVisible();
};

/** The canonical session opens an empty document. */
const typeWords = async (page: Page) => {
  const paragraph = page
    .locator(".layout-page-content .layout-paragraph")
    .first();
  await paragraph.click();
  await page.keyboard.type("The parties agree");
  await expect(paragraph).toContainText("The parties agree");
};

const barTools = (page: Page): Promise<(string | null)[]> =>
  toolbar(page).evaluate((bar) =>
    Array.from(bar.querySelectorAll("[data-folio-tool]"), (tool) =>
      tool.getAttribute("data-folio-tool"),
    ),
  );

/** One row inside the bar: every control whole, and none over another. */
const expectOneRow = async (page: Page, label: string) => {
  const found = await toolbar(page).evaluate((bar) => {
    const box = bar.getBoundingClientRect();
    const controls = Array.from(
      bar.querySelectorAll<HTMLElement>('button, [role="combobox"]'),
      (control) => ({
        name: control.getAttribute("aria-label") ?? control.textContent,
        box: control.getBoundingClientRect(),
      }),
    ).toSorted((a, b) => a.box.left - b.box.left);
    return {
      height: box.height,
      scrolls: bar.scrollWidth > bar.clientWidth,
      pageScrolls: document.documentElement.scrollWidth > window.innerWidth,
      outside: controls
        .filter(
          (control) =>
            control.box.left < box.left - 0.5 ||
            control.box.right > box.right + 0.5 ||
            control.box.top < box.top ||
            control.box.bottom > box.bottom,
        )
        .map(({ name }) => name),
      overlapping: controls
        .filter((control, index) => {
          const next = controls[index + 1];
          return next !== undefined && control.box.right > next.box.left + 0.5;
        })
        .map(({ name }) => name),
      smallest: Math.min(...controls.map((control) => control.box.width)),
    };
  });
  expect(found, label).toEqual({
    height: 44,
    scrolls: false,
    pageScrolls: false,
    outside: [],
    overlapping: [],
    smallest: expect.any(Number),
  });
  expect(found.smallest, label).toBeGreaterThanOrEqual(MINIMUM_TARGET_PX);
};

/** The number of changes to the bar's children over ten frames. */
const changesAtRest = (page: Page): Promise<number> =>
  toolbar(page).evaluate(async (bar) => {
    let changes = 0;
    const observer = new MutationObserver((records) => {
      changes += records.length;
    });
    observer.observe(bar, { childList: true });
    for (let frame = 0; frame < 10; frame += 1) {
      await new Promise((resolve) => requestAnimationFrame(resolve));
    }
    observer.disconnect();
    return changes;
  });

for (const width of WIDTHS) {
  test(`one row at ${width}px in every language, with the mode at its end`, async ({
    page,
  }) => {
    await open(page, width);
    for (const locale of LOCALES) {
      await page.getByTestId("language-select").selectOption(locale);
      const mode = toolbar(page).locator(".folio-tracking-mode");
      await expect(mode).toBeVisible();
      await expect.poll(() => changesAtRest(page)).toBe(0);
      await expectOneRow(page, `${locale} at ${width}px`);
      const ends = await toolbar(page).evaluate((bar) => {
        const last = bar.querySelector(".folio-tracking-mode");
        if (last === null) return null;
        const box = bar.getBoundingClientRect();
        const own = last.getBoundingClientRect();
        return getComputedStyle(bar).direction === "rtl"
          ? own.left - box.left
          : box.right - own.right;
      });
      expect(ends, `${locale}: the mode stands at the end`).toBeLessThan(12);
    }
  });
}

test("a phone keeps undo, emphasis and the comment in the bar", async ({
  page,
}) => {
  await open(page, 390);
  expect(await barTools(page)).toEqual(["history", "emphasis", "comment"]);
  await expect(page.getByTestId("toolbar-more")).toBeVisible();
});

test("a wide bar holds the approved tools, with the style and size in force", async ({
  page,
}) => {
  await open(page, 1280);
  await typeWords(page);
  expect(await barTools(page)).toEqual([
    "history",
    "style",
    "font",
    "fontSize",
    "emphasis",
    "color",
    "highlight",
    "lists",
    "alignment",
    "comment",
    "link",
  ]);
  await expect(page.getByTestId("toolbar-more")).toBeVisible();
  // The size is known only after the bar has drawn, and still shows.
  await expect(toolbar(page).locator(".folio-font-size-picker")).toHaveText(
    /^\d+(?:\.5)?$/u,
  );
  // The style's name, not its id.
  await expect(toolbar(page).locator(".folio-style-picker")).toHaveText(
    "Body Text",
  );
});

/** What a row of the open popup cuts off or lets out, and where its icon is. */
const popupRows = (page: Page) =>
  page.locator(".folio-toolbar-row").evaluateAll((rows) =>
    rows.map((row) => {
      const box = row.getBoundingClientRect();
      const name = row.querySelector<HTMLElement>(".folio-toolbar-row-name");
      const icon = row.querySelector("svg")?.getBoundingClientRect();
      return {
        name: name?.textContent,
        isNameCut: name !== null && name.scrollWidth > name.clientWidth,
        isWide: row.scrollWidth > row.clientWidth,
        iconFromStart:
          getComputedStyle(row).direction === "rtl"
            ? box.right - (icon?.right ?? 0)
            : (icon?.left ?? 0) - box.left,
      };
    }),
  );

for (const locale of LOCALES) {
  test(`the popup names every row in full and reads with the bar: ${locale}`, async ({
    page,
  }) => {
    await open(page, 390);
    await typeWords(page);
    await page.getByTestId("language-select").selectOption(locale);
    await page.getByTestId("toolbar-more").click();
    const popup = page.locator(".folio-default-popover-popup");
    await expect(popup).toHaveCSS("direction", locale === "ar" ? "rtl" : "ltr");
    const rows = await popupRows(page);
    expect(rows.length).toBeGreaterThan(4);
    for (const row of rows) {
      expect(row).toMatchObject({ isNameCut: false, isWide: false });
      expect(row.iconFromStart, row.name ?? "").toBeLessThan(16);
    }
  });
}

test("a switch in the popup says it is on with a check mark", async ({
  page,
}) => {
  await open(page, 390);
  await page.getByTestId("toolbar-more").click();
  const ruler = page.getByTestId("toolbar-toggle-ruler");
  const wasOn = (await ruler.getAttribute("aria-pressed")) === "true";
  const check = ruler.locator("svg.lucide-check");
  await expect(check).toHaveCount(wasOn ? 1 : 0);
  await ruler.click();
  await expect(ruler).toHaveAttribute("aria-pressed", String(!wasOn));
  await expect(check).toHaveCount(wasOn ? 0 : 1);
});

test("on a phone the popup shows every value whole", async ({ page }) => {
  await open(page, 390);
  for (const locale of LOCALES) {
    await page.getByTestId("language-select").selectOption(locale);
    await page.getByTestId("toolbar-more").click();
    const values = page.locator(".folio-toolbar-row .folio-toolbar-picker");
    await expect(values.first()).toBeVisible();
    const cut = await values.evaluateAll((pickers) =>
      pickers
        .flatMap((picker) => Array.from(picker.querySelectorAll("span")))
        .filter((value) => value.scrollWidth > value.clientWidth + 1)
        .map((value) => value.textContent),
    );
    expect(cut, locale).toEqual([]);
    await page.keyboard.press("Escape");
  }
});

test("a wider bar never loses a tool, and the way back shows the same", async ({
  page,
}) => {
  await open(page, 320);
  const widths = Array.from({ length: 13 }, (_, index) => 320 + index * 80);
  const seen: (string | null)[][] = [];
  for (const width of widths) {
    await page.setViewportSize({ width, height: VIEWPORT_HEIGHT });
    await expect.poll(() => changesAtRest(page)).toBe(0);
    const tools = await barTools(page);
    expect((seen.at(-1) ?? []).filter((tool) => !tools.includes(tool))).toEqual(
      [],
    );
    seen.push(tools);
  }
  for (const [index, width] of [...widths.entries()].toReversed()) {
    await page.setViewportSize({ width, height: VIEWPORT_HEIGHT });
    await expect.poll(() => barTools(page)).toEqual(seen[index]);
  }
});

test("text at twice the size still gives one row, settled at once", async ({
  page,
}) => {
  await open(page, 768);
  const normal = await barTools(page);
  await page.addStyleTag({ content: "html { font-size: 32px; }" });
  await expect
    .poll(async () => (await barTools(page)).length)
    .toBeLessThan(normal.length);
  expect(await changesAtRest(page)).toBe(0);
  const cut = await toolbar(page).evaluate(
    (bar) => bar.scrollWidth > bar.clientWidth,
  );
  expect(cut).toBe(false);
});

test("a tool in the popup formats the text and leaves the popup open", async ({
  page,
}) => {
  await open(page, 390);
  await page.locator(".layout-page-content .layout-paragraph").first().click();
  await page.keyboard.press("Home");
  await page.keyboard.press("Shift+End");
  const numbered = page.getByRole("button", { name: /Numbered/u });
  await revealTool(page, numbered);
  await numbered.click();
  await expect(numbered).toHaveAttribute("aria-pressed", "true");
  await numbered.click();
  await expect(numbered).toHaveAttribute("aria-pressed", "false");
  await page.keyboard.press("Escape");
  await expect(numbered).toBeHidden();
});

/** The controls in `scope` the keyboard can stop at, in reading order. */
const enabledControls = (scope: Locator): Promise<(string | null)[]> =>
  scope.evaluate((element) =>
    Array.from(
      element.querySelectorAll<HTMLButtonElement>('button, [role="combobox"]'),
    )
      .filter(
        (control) => !control.disabled && control.getClientRects().length > 0,
      )
      .map((control) => control.getAttribute("aria-label")),
  );

const focusedName = (page: Page): Promise<string | null> =>
  page.evaluate(
    () => document.activeElement?.getAttribute("aria-label") ?? null,
  );

/** What has the focus before each of `count` presses of Tab. */
const tabThrough = async (
  page: Page,
  count: number,
): Promise<(string | null)[]> => {
  const visited: (string | null)[] = [];
  for (let step = 0; step < count; step += 1) {
    visited.push(await focusedName(page));
    await page.keyboard.press("Tab");
  }
  return visited;
};

const popup = (page: Page): Locator =>
  page.locator('[data-folio-toolbar="true"]:not([role])');

const openPopupByKeyboard = async (page: Page) => {
  await page.getByTestId("toolbar-more").focus();
  await page.keyboard.press("Enter");
  await expect(popup(page)).toBeVisible();
};

test("a tool's reason stays out of the way of a popup opened with the mouse", async ({
  page,
}) => {
  await open(page, 390);
  await typeWords(page);
  await chooseMarkupView(page, "No Markup");
  await expect(popup(page)).toBeHidden();
  const reason = page.locator(".folio-control-reason:visible");

  // The popup focuses its first tool, which cannot act in this view.
  await openPopupByKeyboard(page);
  await expect(reason).toHaveCount(1);
  await page.keyboard.press("Escape");
  await expect(popup(page)).toBeHidden();

  await page.getByTestId("toolbar-more").click();
  await expect
    .poll(() =>
      popup(page).evaluate((tools) => tools.contains(document.activeElement)),
    )
    .toBe(true);
  await expect(reason).toHaveCount(0);
  await popup(page)
    .getByRole("combobox")
    .filter({ hasText: "No Markup" })
    .click();
  await page.getByRole("option", { name: "All Markup", exact: true }).click();
  await expect(
    popup(page).getByRole("combobox").filter({ hasText: "All Markup" }),
  ).toBeVisible();
});

test("the keyboard goes through every tool in order, in the bar and in the popup", async ({
  page,
}) => {
  await open(page, 390);
  await typeWords(page);
  const inBar = await enabledControls(toolbar(page));
  expect(inBar.slice(-2)).toEqual(["More formatting", "Editing mode: Editing"]);
  await page
    .getByRole("button", { name: inBar[0] ?? "", exact: true })
    .first()
    .focus();
  expect(await tabThrough(page, inBar.length)).toEqual(inBar);

  await openPopupByKeyboard(page);
  const inPopup = await enabledControls(popup(page));
  expect(inPopup.length).toBeGreaterThan(5);
  await popup(page)
    .locator('button:enabled, [role="combobox"]:enabled')
    .first()
    .focus();
  expect(await tabThrough(page, inPopup.length)).toEqual(inPopup);
});

test("Escape closes the list of a picker first, then the popup", async ({
  page,
}) => {
  await open(page, 390);
  await openPopupByKeyboard(page);
  const style = popup(page).getByRole("combobox", {
    name: "Select paragraph style",
  });
  await style.focus();
  await page.keyboard.press("Enter");
  const list = page.getByRole("listbox");
  await expect(list).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(list).toBeHidden();
  await expect(popup(page)).toBeVisible();
  await expect(style).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(popup(page)).toBeHidden();
  await expect(page.getByTestId("toolbar-more")).toBeFocused();
});

test("a tool or picker used by keyboard in the popup keeps the focus there", async ({
  page,
}) => {
  await open(page, 390);
  await typeWords(page);
  await openPopupByKeyboard(page);
  const numbered = popup(page).getByRole("button", { name: /Numbered/u });
  await numbered.focus();
  for (const isOn of [true, false]) {
    await page.keyboard.press("Enter");
    await expect(numbered).toHaveAttribute("aria-pressed", String(isOn));
    await expect(numbered).toBeFocused();
  }
  const larger = popup(page).getByRole("button", {
    name: "Increase font size",
  });
  await larger.focus();
  await page.keyboard.press("Enter");
  // The next frame is when a command in the bar goes back to the text.
  await page.evaluate(
    () => new Promise((resolve) => requestAnimationFrame(resolve)),
  );
  await expect(larger).toBeFocused();
  const style = popup(page).getByRole("combobox", {
    name: "Select paragraph style",
  });
  await style.focus();
  await page.keyboard.press("Enter");
  await expect(page.getByRole("listbox")).toBeVisible();
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await expect(style).not.toHaveText("Normal");
  await expect(style).toBeFocused();
  await expect(popup(page)).toBeVisible();
});

test("the next change is shown without taking the focus from its button", async ({
  page,
}) => {
  await open(page, 390, "&mode=suggesting");
  await typeWords(page);
  await openPopupByKeyboard(page);
  const next = popup(page).getByRole("button", { name: "Next Change" });
  await next.focus();
  await page.keyboard.press("Enter");
  const selected = () =>
    page.evaluate(() => {
      const state = globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getEditorRef()
        ?.getView()?.state;
      return state?.doc.textBetween(state.selection.from, state.selection.to);
    });
  await expect.poll(selected).toBe("The parties agree");
  await expect(next).toBeFocused();
});

test("the focus follows a tool between the popup and the bar", async ({
  page,
}) => {
  await open(page, 390);
  await openPopupByKeyboard(page);
  const link = page.getByTestId("toolbar-insert-link");
  await popup(page).getByTestId("toolbar-insert-link").focus();
  await page.setViewportSize({ width: 1280, height: VIEWPORT_HEIGHT });
  await expect(toolbar(page).getByTestId("toolbar-insert-link")).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(popup(page)).toBeHidden();
  await link.focus();
  await page.setViewportSize({ width: 390, height: VIEWPORT_HEIGHT });
  await expect(page.getByTestId("toolbar-more")).toBeFocused();
});

test("a host's controls wrap inside the popup on a phone", async ({ page }) => {
  await open(page, 390, "&hostTools");
  await page.getByTestId("toolbar-more").click();
  const last = popup(page).getByRole("textbox", { name: "Host note" });
  await last.scrollIntoViewIfNeeded();
  const outside = await popup(page).evaluate((element) => {
    const box = element.getBoundingClientRect();
    return Array.from(
      element.querySelectorAll(".folio-toolbar-host > *"),
      (control) => control.getBoundingClientRect(),
    ).filter(
      (control) =>
        control.width === 0 ||
        control.left < box.left - 1 ||
        control.right > box.right + 1,
    ).length;
  });
  expect(outside).toBe(0);
  const search = popup(page).getByRole("searchbox", { name: "Host search" });
  await search.click();
  await page.keyboard.type("lease");
  await expect(search).toHaveValue("lease");
  await expect(popup(page)).toBeVisible();
});

test("a host's search field in the bar takes the typing", async ({ page }) => {
  await open(page, 2400, "&hostTools");
  await typeWords(page);
  const search = toolbar(page).getByRole("searchbox", { name: "Host search" });
  await search.click();
  await expect.poll(() => changesAtRest(page)).toBe(0);
  await expect(search).toBeFocused();
  await page.keyboard.type("lease");
  await expect(search).toHaveValue("lease");
});

test("a mode the host holds fast is named, with nothing to choose", async ({
  page,
}) => {
  await open(page, 1280, "&mode=suggesting&fixedMode");
  const mode = toolbar(page).getByLabel("Editing mode: Suggesting");
  await expect(mode).toHaveText(/Suggesting/u);
  await expect(
    toolbar(page).getByRole("combobox", { name: /mode/u }),
  ).toHaveCount(0);
});

test("the mode switches between editing and suggesting on a phone", async ({
  page,
}) => {
  await open(page, 390);
  await expectTrackingMode(page, "Editing");
  await chooseTrackingMode(page, "Suggesting");
  await chooseTrackingMode(page, "Editing");
});

test("the keyboard chooses the mode, hears it and types in it", async ({
  page,
}) => {
  await open(page, 1280);
  const mode = page.getByRole("combobox", { name: /^Editing mode/u });
  await mode.focus();
  for (const name of ["Suggesting", "Editing"] as const) {
    await page.keyboard.press("Enter");
    const options = page.getByRole("listbox").getByRole("option");
    await expect(options).toHaveCount(2);
    // The mode in force is the one the list says is chosen.
    await expect(
      page.getByRole("listbox").getByRole("option", { selected: true }),
    ).not.toHaveAccessibleName(name);
    await page.keyboard.press(name === "Suggesting" ? "ArrowDown" : "ArrowUp");
    await page.keyboard.press("Enter");
    await expect(options).toHaveCount(0);
    // Focus is back on the control, whose name now says the new mode.
    await expect(mode).toBeFocused();
    await expect(mode).toHaveAccessibleName(`Editing mode: ${name}`);
    await page
      .locator(".layout-page-content .layout-paragraph")
      .first()
      .click();
    await page.keyboard.press("End");
    await page.keyboard.type("Z");
    const tracked = await page.evaluate(() => {
      const state = globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getEditorRef()
        ?.getView()?.state;
      return state?.selection.$from.nodeBefore?.marks.some(
        ({ type }) => type.name === "insertion",
      );
    });
    expect(tracked, name).toBe(name === "Suggesting");
    await mode.focus();
  }
});

test("the link button links the selected words", async ({ page }) => {
  await open(page, 390);
  await typeWords(page);
  await page.keyboard.press("Home");
  await page.keyboard.press("Shift+End");
  const link = page.getByTestId("toolbar-insert-link");
  await revealTool(page, link);
  await link.click();
  const address = page.getByRole("textbox", { name: "Address" });
  await expect(address).toBeVisible();
  await address.fill("example.com/terms");
  await page.getByRole("button", { name: "Insert", exact: true }).click();
  await expect(
    page
      .locator('.layout-page-content a[href="https://example.com/terms"]')
      .first(),
  ).toBeVisible();
});

test("the comment button opens a comment on the selected words", async ({
  page,
}) => {
  await open(page, 390);
  const comment = page.getByTestId("toolbar-add-comment");
  await expect(comment).toBeDisabled();
  await typeWords(page);
  await page.keyboard.press("Home");
  await page.keyboard.press("Shift+End");
  await expect(comment).toBeEnabled();
  await comment.click();
  await expect(page.getByPlaceholder("Add a comment...")).toBeFocused();
});

const CHANGE_TOOLS = [
  "Previous Change",
  "Next Change",
  "Accept Change",
  "Reject Change",
] as const;

/** An inserted text in the body, and a header, a footer and a footnote. */
const docxWithChangeAndStories = () => {
  const document = createEmptyDocument({ initialText: "Body " });
  const body = document.package.document.content.at(0);
  if (body?.type !== "paragraph")
    throw new TypeError("Expected a body paragraph.");
  body.content.push(
    {
      type: "insertion",
      info: { id: 7, author: "Reviewer", date: "2026-01-01T00:00:00Z" },
      content: [
        { type: "run", content: [{ type: "text", text: "added words" }] },
      ],
    },
    { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
  );
  const paragraph = (text: string) => ({
    type: "paragraph" as const,
    content: [
      { type: "run" as const, content: [{ type: "text" as const, text }] },
    ],
  });
  document.package.headers = new Map([
    [
      "rIdHeader",
      {
        type: "header",
        hdrFtrType: "default",
        content: [paragraph("Header words")],
      },
    ],
  ]);
  document.package.footers = new Map([
    [
      "rIdFooter",
      {
        type: "footer",
        hdrFtrType: "default",
        content: [paragraph("Footer words")],
      },
    ],
  ]);
  document.package.document.finalSectionProperties = {
    ...document.package.document.finalSectionProperties,
    headerReferences: [{ type: "default", rId: "rIdHeader" }],
    footerReferences: [{ type: "default", rId: "rIdFooter" }],
  };
  document.package.footnotes = [
    { type: "footnote", id: 1, content: [paragraph("Note words")] },
  ];
  return createDocx(document);
};

const STORIES = [
  { name: "header", opener: ".layout-page-header" },
  { name: "footer", opener: ".layout-page-footer" },
  { name: "note", opener: '[data-note-kind="footnote"][data-note-id="1"]' },
] as const;

for (const { name, opener } of STORIES) {
  test(`in a ${name} the change tools stand in the bar, disabled with the reason`, async ({
    page,
  }) => {
    await open(page, 1920);
    const bytes = [...new Uint8Array(await docxWithChangeAndStories())];
    expect(await evaluateCanonicalLoad(page, bytes)).toBe(true);
    const content = page.locator(".layout-page-content").first();
    await expect(content).toContainText("added words");
    await content.getByText("added words").click();
    const accept = toolbar(page).getByRole("button", { name: "Accept Change" });
    await expect(accept).toBeEnabled();

    await page.locator(opener).first().dblclick();
    for (const label of CHANGE_TOOLS) {
      const tool = toolbar(page).getByRole("button", { name: label });
      await expect(tool, label).toHaveAttribute("aria-disabled", "true");
      await expect(tool, label).toHaveAccessibleDescription(
        "Changes can be reviewed in the main text only.",
      );
      // A press by hand; Playwright waits for a disabled control otherwise.
      await tool.click({ force: true });
    }
    await expect(accept).toHaveAttribute("aria-disabled", "true");
    await expect(content).toContainText("added words");
    const insertions = await page.evaluate(() => {
      let count = 0;
      globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getEditorRef()
        ?.getView()
        ?.state.doc.descendants((node) => {
          count += node.marks.filter(
            (mark) => mark.type.name === "insertion",
          ).length;
        });
      return count;
    });
    expect(insertions).toBe(1);
  });
}
