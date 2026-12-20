import { expect, test } from "@playwright/test";

import type {} from "../parity/canonicalBridge";
import { reactPort, vuePort } from "../parity/canonicalInteractionAssertions";

/** A short line between two long ones; equal letters make columns comparable. */
const LINES = ["MMMMMMMM", "M", "MMMM"];

type Key = { key: string; isComposing: boolean };

for (const [adapter, port] of [
  ["React", reactPort],
  ["Vue", vuePort],
] as const) {
  test(`Up and Down keep the column through a short line [${adapter}]`, async ({
    page,
  }) => {
    await page.goto(`http://localhost:${port}/?session=canonical`);
    await page.waitForFunction(() => globalThis.__folioCanonicalReady === true);
    await page
      .locator(".layout-page")
      .first()
      .click({ position: { x: 150, y: 110 } });
    for (const [index, line] of LINES.entries()) {
      if (index > 0) await page.keyboard.press("Enter");
      await page.keyboard.type(line);
    }
    await expect(page.locator(".layout-page-content .layout-line")).toHaveText(
      LINES,
    );

    // One task for all the keys: nothing can be drawn between them.
    const press = (keys: Key[]) =>
      page.evaluate((inits) => {
        const view = globalThis.__folioPlayground
          ?.getEditorRef()
          ?.getEditorRef()
          ?.getView();
        if (!view) throw new Error("The editor view is unavailable.");
        return inits.map((init) => {
          view.dom.dispatchEvent(
            new KeyboardEvent("keydown", {
              bubbles: true,
              cancelable: true,
              ...init,
            }),
          );
          const { $head } = view.state.selection;
          return [$head.index(0), $head.parentOffset];
        });
      }, keys);

    const down = { key: "ArrowDown", isComposing: false };
    const up = { key: "ArrowUp", isComposing: false };
    expect(await press([up, up, down, down, up, up])).toEqual([
      [1, 1],
      [0, 4],
      [1, 1],
      [2, 4],
      [1, 1],
      [0, 4],
    ]);
    expect(await press([{ ...down, isComposing: true }])).toEqual([[0, 4]]);

    // A letter and the key after it, with no redraw between them.
    const typeThenPress = (key: string) =>
      page.evaluate((pressed) => {
        const view = globalThis.__folioPlayground
          ?.getEditorRef()
          ?.getEditorRef()
          ?.getView();
        if (!view) throw new Error("The editor view is unavailable.");
        view.dom.dispatchEvent(
          new InputEvent("beforeinput", {
            bubbles: true,
            cancelable: true,
            inputType: "insertText",
            data: "M",
          }),
        );
        view.dom.dispatchEvent(
          new KeyboardEvent("keydown", {
            bubbles: true,
            cancelable: true,
            key: pressed,
          }),
        );
        const { $head } = view.state.selection;
        return [$head.index(0), $head.parentOffset];
      }, key);
    expect(await press([{ key: "Home", isComposing: false }])).toEqual([
      [0, 0],
    ]);
    expect(await typeThenPress("ArrowDown")).toEqual([1, 1]);
    expect(await typeThenPress("ArrowDown")).toEqual([2, 2]);
    expect(await typeThenPress("End")).toEqual([2, 5]);
    expect(await typeThenPress("ArrowUp")).toEqual([1, 2]);
  });
}
