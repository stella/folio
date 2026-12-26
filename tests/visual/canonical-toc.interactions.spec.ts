import { expect, type Page, test } from "@playwright/test";

import { parseDocx } from "../../packages/core/src/docx/parser";
import { createDocx } from "../../packages/core/src/docx/rezip";
import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import type {} from "../parity/canonicalBridge";
import type {} from "../parity/canonicalFuzzErrors";
import { evaluateCanonicalLoad } from "../parity/canonicalLoadEvaluation";
import { PLAYGROUND_PORTS } from "../parity/playgroundHosts";
import { revealTool } from "../support/editorToolbar";

const MODIFIER = process.platform === "darwin" ? "Meta" : "Control";
const snapshot = async (page: Page) => {
  await page.waitForFunction(() => globalThis.__folioCanonical?.canSnapshot());
  const value = await page.evaluate(() =>
    globalThis.__folioCanonical?.snapshot(),
  );
  expect(value?.active).toBe(true);
  expect(value?.projectionMatchesCanonical).toBe(true);
  expect(value?.projectionJSON).toEqual(value?.canonicalProjectionJSON);
  if (!value?.document) throw new TypeError("Missing canonical TOC document");
  return { ...value, document: value.document };
};
for (const { adapter, port } of [
  {
    adapter: "React",
    port: PLAYGROUND_PORTS.react,
  },
  {
    adapter: "Vue",
    port: PLAYGROUND_PORTS.vue,
  },
]) {
  test(`canonical TOC toolbar retains bookmark targets and exact history in ${adapter}`, async ({
    page,
  }) => {
    test.setTimeout(90_000);
    const document = createEmptyDocument({ initialText: "Heading😀" });
    const heading = document.package.document.content.at(0);
    if (heading?.type !== "paragraph")
      throw new TypeError("Missing TOC heading");
    heading.paraId = "12345678";
    heading.formatting = { outlineLevel: { kind: "heading", level: 0 } };
    document.package.document.content.push({
      type: "paragraph",
      paraId: "23456789",
      content: [
        { type: "run", content: [{ type: "text", text: "Body text" }] },
      ],
    });
    const source = await createDocx(document);
    await page.goto(`http://localhost:${port}/?session=canonical`);
    await page.waitForSelector(".layout-page");
    expect(await evaluateCanonicalLoad(page, [...new Uint8Array(source)])).toBe(
      true,
    );
    expect(
      await page.evaluate(() =>
        globalThis.__folioCanonical?.setMode("editing"),
      ),
    ).toBe(true);
    expect(
      await page.evaluate(() => globalThis.__folioCanonical?.select(14, 17)),
    ).toBe(true);
    const insert = async () => {
      if (adapter === "React") {
        const insertToc = page.getByRole("button", {
          name: "Insert table of contents",
          exact: true,
        });
        await revealTool(page, insertToc);
        await insertToc.click();
      } else {
        await page.getByRole("button", { name: "Insert", exact: true }).click();
        await page
          .getByRole("button", { name: "Table of Contents", exact: true })
          .click();
      }
    };
    const before = await snapshot(page);
    await insert();
    const after = await snapshot(page);
    expect(after.document).not.toEqual(before.document);
    const fields = after.document.package.document.content.flatMap(
      (paragraph) =>
        paragraph.type === "paragraph"
          ? paragraph.content.filter((item) => item.type === "complexField")
          : [],
    );
    expect(fields).toHaveLength(1);
    await page.keyboard.press(`${MODIFIER}+z`);
    const undone = await snapshot(page);
    expect(undone.document).toEqual(before.document);
    expect(undone.selectionJSON).toEqual(before.selectionJSON);
    await page.keyboard.press(`${MODIFIER}+Shift+z`);
    const redone = await snapshot(page);
    expect(redone.document).toEqual(after.document);
    expect(redone.selectionJSON).toEqual(after.selectionJSON);
    await insert();
    const regenerated = await snapshot(page);
    const currentFields = regenerated.document.package.document.content.flatMap(
      (paragraph) =>
        paragraph.type === "paragraph"
          ? paragraph.content.filter((item) => item.type === "complexField")
          : [],
    );
    expect(currentFields).toHaveLength(2);
    expect(currentFields.map((field) => field.instruction)).toEqual([
      fields.at(0)?.instruction,
      fields.at(0)?.instruction,
    ]);
    const bytes = await page.evaluate(() =>
      globalThis.__folioCanonical?.save(),
    );
    expect(bytes).toBeTruthy();
    if (!bytes) throw new TypeError("Missing TOC save");
    const reopened = await parseDocx(new Uint8Array(bytes).buffer);
    const reopenedFields = reopened.package.document.content.flatMap(
      (paragraph) =>
        paragraph.type === "paragraph"
          ? paragraph.content.filter((item) => item.type === "complexField")
          : [],
    );
    expect(reopenedFields.map((field) => field.instruction)).toEqual(
      currentFields.map((field) => field.instruction),
    );
    expect(await evaluateCanonicalLoad(page, bytes)).toBe(true);
    expect(
      (await snapshot(page)).document.package.document.content.flatMap(
        (paragraph) =>
          paragraph.type === "paragraph"
            ? paragraph.content
                .filter((item) => item.type === "complexField")
                .map((field) => field.instruction)
            : [],
      ),
    ).toEqual(currentFields.map((field) => field.instruction));
    expect(
      await page.evaluate(() =>
        globalThis.__folioCanonical?.setMode("suggesting"),
      ),
    ).toBe(true);
    await page.evaluate(() => {
      globalThis.__folioCanonicalFuzzErrors = [];
    });
    // A suggested contents list is recorded as inserted paragraphs.
    const beforeSuggestion = await snapshot(page);
    await insert();
    const suggested = await snapshot(page);
    expect(suggested.document).not.toEqual(beforeSuggestion.document);
    expect(
      JSON.stringify(suggested.document.package.document.content),
    ).toContain('"author":');
    if (adapter === "React") {
      const errors = await page.evaluate(
        () => globalThis.__folioCanonicalFuzzErrors,
      );
      expect(errors).toEqual([]);
    }
  });
}
