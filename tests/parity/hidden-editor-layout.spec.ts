import { WINDOW_SLACK } from "../../packages/core/src/prosemirror/plugins/hiddenEditorLayoutWindow";
import { buildScrollRootDocument } from "../support/scrollRootDocument";
import {
  ensureLiveView,
  expect,
  forEachAdapter,
  openCanonicalEditor,
} from "./parity-fixture";

const FILLER_PAGES = 80;
/**
 * A caret's one block, and at most {@link WINDOW_SLACK} blocks either side of
 * it: the window keeps its slack when it moves.
 */
const MOST_LAID_OUT_BLOCKS = 1 + 2 * WINDOW_SLACK;
const EDITOR = ".paged-editor__hidden-pm > .ProseMirror";
const BLOCKS = `${EDITOR} > *`;

forEachAdapter(
  "the hidden editor contains distant blocks and keeps native selection geometry",
  async (adapter, { page }) => {
    const errors: string[] = [];
    page.on("pageerror", (error) => errors.push(error.message));
    const bytes = await buildScrollRootDocument({ fillerPages: FILLER_PAGES });
    await page.route("**/fixtures/scroll-root.docx", (route) =>
      route.fulfill({
        body: Buffer.from(bytes),
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      }),
    );
    await openCanonicalEditor(page, adapter, "scroll-root.docx");
    await ensureLiveView(page);
    // In WebKit, the Vue scroll panel can change height a second time
    // during the initial observer delivery. Only allow that opening warning.
    if (
      adapter.name === "vue" &&
      page.context().browser()?.browserType().name() === "webkit" &&
      errors.length > 0
    ) {
      expect(errors).toEqual([
        "ResizeObserver loop completed with undelivered notifications.",
      ]);
      errors.length = 0;
    }

    const blocks = page.locator(BLOCKS);
    await expect.poll(() => blocks.count()).toBeGreaterThan(FILLER_PAGES);
    const naturalBlocks = () =>
      blocks.evaluateAll(
        (elements) =>
          elements.filter(
            (element) => getComputedStyle(element).contain !== "strict",
          ).length,
      );
    await expect.poll(naturalBlocks).toBeLessThanOrEqual(MOST_LAID_OUT_BLOCKS);
    await expect(blocks.last()).toHaveCSS("content-visibility", "visible");
    await expect(blocks.last()).toHaveCSS("height", "24px");
    const text = () =>
      page.evaluate(() => window.__folioParity?.getDocumentText() ?? "");
    const before = await text();

    // The block that takes the selection, and its neighbours, are laid out
    // in the same update, so the browser edits and composes in laid-out text.
    const target = Math.floor(FILLER_PAGES / 2);
    await page.locator(EDITOR).first().focus();
    const laidOutAfterSelecting = await blocks
      .nth(target)
      .evaluate((element) => {
        const text = document
          .createTreeWalker(element, NodeFilter.SHOW_TEXT)
          .nextNode();
        if (text === null) throw new Error("the block has no text");
        document.getSelection()?.collapse(text, 1);
        return new Promise<boolean[]>((resolve) => {
          // ProseMirror reads the selection on `selectionchange`.
          document.addEventListener(
            "selectionchange",
            () =>
              queueMicrotask(() =>
                resolve(
                  [
                    element.previousElementSibling,
                    element,
                    element.nextElementSibling,
                  ].map(
                    (block) =>
                      block !== null &&
                      getComputedStyle(block).contain !== "strict",
                  ),
                ),
              ),
            { once: true },
          );
        });
      });
    expect(laidOutAfterSelecting).toEqual([true, true, true]);
    await expect
      .poll(() =>
        page.evaluate(() => {
          const selection = document.getSelection();
          if (selection === null || selection.rangeCount === 0) return 0;
          return selection.getRangeAt(0).getClientRects().length;
        }),
      )
      .toBeGreaterThan(0);
    await expect.poll(naturalBlocks).toBeLessThanOrEqual(MOST_LAID_OUT_BLOCKS);

    const caret = () =>
      page.locator(EDITOR).evaluate((root) => {
        const selection = document.getSelection();
        if (!selection?.focusNode) return null;
        const index = Array.from(root.children).findIndex((child) =>
          child.contains(selection.focusNode),
        );
        return {
          index,
          offset: selection.focusOffset,
          collapsed: selection.isCollapsed,
        };
      });
    await page.keyboard.press("Home");
    await expect
      .poll(caret)
      .toEqual({ index: target, offset: 0, collapsed: true });
    await page.keyboard.press("End");
    await expect.poll(caret).toEqual({
      index: target,
      offset: (await blocks.nth(target).textContent())?.length,
      collapsed: true,
    });
    await page.keyboard.press("ArrowDown");
    await expect.poll(caret).toMatchObject({ index: target + 1 });
    await page.keyboard.press("ArrowUp");
    await expect.poll(caret).toMatchObject({ index: target });
    for (let step = 1; step <= WINDOW_SLACK + 1; step++) {
      await page.keyboard.press("Shift+ArrowDown");
      await expect
        .poll(caret)
        .toMatchObject({ index: target + step, collapsed: false });
    }
    await expect(blocks.nth(target + WINDOW_SLACK + 2)).not.toHaveCSS(
      "contain",
      "strict",
    );
    expect(await text()).toBe(before);

    // Jump outside the current window, click the painted text and type there.
    await page.evaluate(() =>
      window.__folioParity?.scrollToPage(3, "document"),
    );
    const far = page
      .locator(".layout-page-content .layout-paragraph")
      .getByText("Filler page 1", { exact: true })
      .first();
    await far.click();
    await page.keyboard.type("Z");
    await expect.poll(() => blocks.nth(2).textContent()).toContain("Z");
    expect((await text()).replace("Z", "")).toBe(before);
    expect(errors).toEqual([]);
  },
);
