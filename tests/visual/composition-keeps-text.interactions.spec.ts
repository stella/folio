import { type CDPSession, expect, type Page } from "@playwright/test";

import { createDocx } from "../../packages/core/src/docx/rezip";
import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import {
  clearRefusals,
  expectNoRefusals,
  loadReady,
  reactPort,
  select,
  snapshot,
  vuePort,
} from "../parity/canonicalInteractionAssertions";
import { canonicalLoadFixture } from "../parity/canonicalLoadFixture";
import { assertCanonicalInputTimersSettled, test } from "./canonicalTimerProbe";

/** Rebuilds the composing paragraph's nodes, as a browser or extension may. */
const rewriteParagraph = (page: Page) =>
  page.evaluate(() => {
    const paragraph = document.activeElement?.querySelector("p");
    if (!paragraph) throw new TypeError("Missing the composing paragraph");
    const bold = document.createElement("strong");
    bold.textContent = paragraph.textContent;
    paragraph.replaceChildren(bold);
  });

const compose = (cdp: CDPSession, text: string) =>
  cdp.send("Input.imeSetComposition", {
    text,
    selectionStart: text.length,
    selectionEnd: text.length,
  });

for (const { adapter, port } of [
  { adapter: "React", port: reactPort },
  { adapter: "Vue", port: vuePort },
])
  for (const rewritten of [false, true])
    test(`${adapter} keeps syllables composed one after another${rewritten ? " in a rewritten paragraph" : ""}`, async ({
      page,
    }) => {
      const source = await canonicalLoadFixture(
        await createDocx(createEmptyDocument({ initialText: "alpha" })),
      );
      await page.goto(`http://localhost:${port}/?session=canonical`);
      await page.waitForSelector(".layout-page");
      await loadReady(page, source);
      await assertCanonicalInputTimersSettled(page);
      await select(page, 3, 3);
      await clearRefusals(page);
      const cdp = await page.context().newCDPSession(page);
      for (const [updates, final] of [
        [["ㅎ", "하"], "한"],
        [["ㄱ", "그"], "글"],
      ] as const) {
        for (const text of updates) await compose(cdp, text);
        if (rewritten) {
          await rewriteParagraph(page);
          // The input method goes on with its whole text.
          await compose(cdp, final);
        }
        await cdp.send("Input.insertText", { text: final });
      }
      await page.waitForFunction(
        () => globalThis.__folioCanonicalInputTimers?.size === 0,
      );
      await assertCanonicalInputTimersSettled(page);
      await expectNoRefusals(page);
      const after = await snapshot(page);
      expect(after?.projectionMatchesCanonical).toBe(true);
      expect(JSON.stringify(after?.projectionJSON)).toContain("al한글pha");
    });
