import type { Page } from "@playwright/test";

import {
  ensureLiveView,
  expect,
  forEachAdapter,
  openCanonicalEditor,
} from "./parity-fixture";

// What a host pushes into the editor's own plugins shows in the running
// editor, and goes when the host takes it away. The preview is painted on the
// pages in both editors and AI citations mark the editing view.

const FAMILY_META = "stll.folio.meta.";

const push = async (page: Page, family: string, payload: unknown) =>
  await page.evaluate(
    ([key, value]) => {
      const view = globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getEditor()
        ?.getView();
      if (!view) throw new Error("no editing view");
      view.dispatch(view.state.tr.setMeta(key, value));
    },
    [`${FAMILY_META}${family}`, payload] as const,
  );

/**
 * Where the editors differ: only React draws AI suggestions over its pages by
 * default. Each side is checked, so an editor that changes has to change this.
 */
const PAINTED_SUGGESTIONS = { react: 1, vue: 0 } as const;

const RANGE = { from: 1, to: 6 };

forEachAdapter(
  "a template value, a suggestion and a citation show until the host takes them away",
  async (adapter, { page }) => {
    await openCanonicalEditor(page, adapter);
    await ensureLiveView(page);
    await page.locator(".layout-page-content .layout-line").first().click();
    await page.keyboard.type("{{ client }}");
    const pages = page.locator(".paged-editor__pages");
    await expect(pages).toContainText("{{ client }}");

    await push(page, "templatePreviewValues", {
      preview: { mode: "highlighted", values: { client: "Alpha Limited" } },
    });
    await expect(pages).toContainText("Alpha Limited");
    await expect(pages).not.toContainText("{{ client }}");
    const value = pages.locator(".folio-template-preview-run").first();
    await expect(value).toBeVisible();
    await expect(value).toHaveCSS("border-radius", "3px");
    await expect(page.getByText("Alpha Limited")).toHaveCount(2);
    // The caret after the marker stands after the value, not among its letters.
    await expect
      .poll(async () => {
        const caret = await page
          .locator("[data-folio-caret-rect]")
          .first()
          .boundingBox();
        const text = await value.boundingBox();
        if (!caret || !text) return Number.NaN;
        return Math.abs(caret.x - (text.x + text.width));
      })
      .toBeLessThan(2);

    const suggestion = {
      id: "suggestion",
      topic: "Wording",
      severity: "style",
      range: RANGE,
      originalText: "",
      suggestedText: "Hello",
      contextBefore: "",
      contextAfter: "",
      rationale: "",
      status: "pending",
    };
    await push(page, "aiSuggestionDecorations", {
      type: "set",
      suggestions: [suggestion],
    });
    await push(page, "aiCitationDecorations", {
      type: "set",
      citations: [{ id: "citation", ...RANGE }],
    });
    const editing = page.locator(".ProseMirror").first();
    await expect(editing.locator(".folio-ai-citation")).not.toHaveCount(0);
    await expect(
      page
        .locator("[data-folio-ai-suggestions-overlay] .folio-ai-suggestion")
        .filter({ visible: true }),
      `AI suggestions the ${adapter.name} editor draws over its pages`,
    ).toHaveCount(PAINTED_SUGGESTIONS[adapter.name]);

    await push(page, "templatePreviewValues", { preview: null });
    await push(page, "aiSuggestionDecorations", {
      type: "set",
      suggestions: [],
    });
    await push(page, "aiCitationDecorations", { type: "set", citations: [] });
    await expect(pages).toContainText("{{ client }}");
    await expect(pages).not.toContainText("Alpha Limited");
    await expect(page.locator(".folio-ai-suggestion")).toHaveCount(0);
    await expect(page.locator(".folio-ai-citation")).toHaveCount(0);
  },
);

forEachAdapter(
  "a click on a value wrapped over lines stays out of its marker",
  async (adapter, { page }) => {
    await openCanonicalEditor(page, adapter);
    await ensureLiveView(page);
    await page.locator(".layout-page-content .layout-line").first().click();
    await page.keyboard.press("End");
    await page.keyboard.press("Enter");
    await page.keyboard.type("For {{ client }} only");
    const words = Array.from({ length: 60 }, () => "company").join(" ");
    await push(page, "templatePreviewValues", {
      preview: { mode: "plain", values: { client: words } },
    });
    const pieces = page.locator(
      ".paged-editor__pages .folio-template-preview-run",
    );
    await expect.poll(async () => await pieces.count()).toBeGreaterThan(2);
    const read = async () =>
      await page.evaluate(() => {
        const state = globalThis.__folioPlayground
          ?.getEditorRef()
          ?.getEditor()
          ?.getView()?.state;
        if (!state) throw new Error("no editing view");
        const { $from, $to } = state.selection;
        return {
          text: $from.parent.textContent,
          from: $from.parentOffset,
          to: $to.parentOffset,
        };
      });
    const { text } = await read();
    const start = text.indexOf("{{");
    const end = text.indexOf("}}") + 2;

    const count = await pieces.count();
    for (let index = 0; index < count; index += 1)
      for (const part of [0.1, 0.5, 0.9]) {
        const box = await pieces.nth(index).boundingBox();
        if (!box) throw new Error("the value is not painted");
        await page.mouse.click(
          box.x + box.width * part,
          box.y + box.height / 2,
        );
        await expect
          .poll(async () => {
            const { from, to } = await read();
            return from === to && (from === start || from === end);
          })
          .toBe(true);
        // A second click soon after would count as a double click.
        await page.keyboard.press("Home");
      }

    // Typed on the middle line, a letter goes beside the value.
    const middle = await pieces.nth(1).boundingBox();
    if (!middle) throw new Error("the value is not painted");
    await page.mouse.click(
      middle.x + middle.width / 2,
      middle.y + middle.height / 2,
    );
    await page.keyboard.type("x");
    await expect
      .poll(async () => (await read()).text)
      .toMatch(/^For (?:x\{\{ client \}\}|\{\{ client \}\}x) only$/u);
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(async () => (await read()).text).toBe(text);

    await page.mouse.dblclick(
      middle.x + middle.width / 2,
      middle.y + middle.height / 2,
    );
    await expect
      .poll(async () => {
        const { from, to } = await read();
        return [from, to];
      })
      .toEqual([start, end]);
  },
);
