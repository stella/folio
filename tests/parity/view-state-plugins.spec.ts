import type { Page } from "@playwright/test";

import {
  ensureLiveView,
  expect,
  forEachAdapter,
  openCanonicalEditor,
} from "./parity-fixture";

// What a host pushes into the editor's own plugins shows in the running
// editor, and goes when the host takes it away. The preview is painted on the
// pages in both editors; AI suggestions are the React editor's alone, drawn over
// its pages; AI citations mark the editing view.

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
    if (adapter.name === "react")
      await expect(
        page
          .locator("[data-folio-ai-suggestions-overlay] .folio-ai-suggestion")
          .first(),
      ).toBeVisible();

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
