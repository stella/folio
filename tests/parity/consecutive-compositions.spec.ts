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

// Phone keyboards finish a word and type the next letter at once: its key names
// no letter, and no composition begins for it.
forEachAdapter(
  "a letter typed right after composed text stands beside it",
  async (adapter, { page }) => {
    await openCanonicalEditor(page, adapter);
    await ensureLiveView(page);
    await page.locator(".layout-page-content .layout-line").first().click();
    await page.keyboard.press("End");
    await page.keyboard.press("Enter");
    await page.keyboard.type(INTRO);
    const cdp = await page.context().newCDPSession(page);
    const line = async () =>
      await page.evaluate(
        () =>
          globalThis.__folioPlayground?.getEditorRef()?.getEditor()?.getView()
            ?.state.selection.$head.parent.textContent,
      );
    let written = INTRO;
    for (const [word, letter] of [
      ["hello", "o"],
      ["a", "a"],
      ["契約", "契"],
    ] as const) {
      // Sent together, so that the letter comes while the word still settles.
      await Promise.all([
        cdp.send("Input.imeSetComposition", {
          text: word,
          selectionStart: word.length,
          selectionEnd: word.length,
        }),
        cdp.send("Input.insertText", { text: word }),
        cdp.send("Input.dispatchKeyEvent", {
          type: "rawKeyDown",
          windowsVirtualKeyCode: 229,
          key: "Unidentified",
        }),
        cdp.send("Input.insertText", { text: letter }),
      ]);
      written += word + letter;
      await expect.poll(line).toBe(written);
    }
    await expect(page.locator(".paged-editor__pages")).toContainText(written);
  },
);
