import { driveBrowserIme } from "../visual/browserImeDriver";
import {
  ensureLiveView,
  expect,
  forEachAdapter,
  openCanonicalEditor,
} from "./parity-fixture";

const INTRO = "Before ";

// Syllables composed one after another, as Korean is written: the next begins
// as soon as the one before it is committed.
forEachAdapter(
  "text composed in quick succession stays, and what is cancelled does not",
  async (adapter, { page }) => {
    await openCanonicalEditor(page, adapter);
    await ensureLiveView(page);
    await page.locator(".layout-page-content .layout-line").first().click();
    await page.keyboard.press("End");
    await page.keyboard.press("Enter");
    await page.keyboard.type(INTRO);

    const compose = async (
      updates: string[],
      completion: "commit" | "cancel" = "commit",
    ) =>
      await driveBrowserIme(page, {
        kind: "imeReplacement",
        updates,
        completion,
      });
    await compose(["ㅎ", "하", "한"]);
    await compose(["ㄱ", "그", "글"]);
    await compose(["か"], "cancel");
    await compose(["ㅇ", "이"]);
    await page.keyboard.type("q");
    await compose(["日本"]);

    const line = async () =>
      await page.evaluate(
        () =>
          globalThis.__folioPlayground?.getEditorRef()?.getEditor()?.getView()
            ?.state.selection.$head.parent.textContent,
      );
    const pages = page.locator(".paged-editor__pages");
    await expect(pages).toContainText(`${INTRO}한글이q日本`);
    await expect.poll(line).toBe(`${INTRO}한글이q日本`);

    // Each composition and the typed letter is a step of its own.
    for (const left of ["한글이q", "한글이", "한글", "한", ""]) {
      await page.keyboard.press("ControlOrMeta+z");
      await expect.poll(line).toBe(INTRO + left);
    }
  },
);
