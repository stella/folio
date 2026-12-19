import { expect, type Page, test } from "@playwright/test";

import { parseDocx } from "../../packages/core/src/docx/parser";
import { createDocx } from "../../packages/core/src/docx/rezip";
import type { Document } from "../../packages/core/src/types/document";
import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import { createEmptyHeaderFooter } from "../../packages/core/src/utils/headerFooter";
import type {} from "../parity/canonicalBridge";
import { evaluateCanonicalLoad } from "../parity/canonicalLoadEvaluation";
import { PLAYGROUND_PORTS } from "../parity/playgroundHosts";

const MODIFIER = process.platform === "darwin" ? "Meta" : "Control";
const adapters = [
  { name: "React", port: PLAYGROUND_PORTS.react },
  {
    name: "Vue",
    port: PLAYGROUND_PORTS.vue,
  },
] as const;

type SetHeaderFooterTextOptions = {
  document: Document;
  position: "header" | "footer";
  text: string;
};

const setHeaderFooterText = ({
  document,
  position,
  text,
}: SetHeaderFooterTextOptions): string => {
  const parts =
    position === "header" ? document.package.headers : document.package.footers;
  const identity = [...(parts?.keys() ?? [])].at(0);
  if (!identity || !parts) throw new TypeError(`Missing ${position} fixture.`);
  const part = parts.get(identity);
  if (!part) throw new TypeError(`Missing ${position} part.`);
  parts.set(identity, {
    ...part,
    content: [
      {
        type: "paragraph",
        content: [{ type: "run", content: [{ type: "text", text }] }],
      },
    ],
  });
  return identity;
};

const canonicalSnapshot = async (page: Page) => {
  await page.waitForFunction(() => globalThis.__folioCanonical?.canSnapshot());
  const current = await page.evaluate(() =>
    globalThis.__folioCanonical?.snapshot(),
  );
  expect(current?.active).toBe(true);
  expect(current?.projectionMatchesCanonical).toBe(true);
  if (!current?.document)
    throw new TypeError("Canonical document unavailable.");
  return { ...current, document: current.document };
};

const canonicalVersion = async (page: Page) => {
  const version = await page.evaluate(() =>
    globalThis.__folioCanonical?.committedVersion(),
  );
  if (typeof version !== "number")
    throw new TypeError("Canonical version unavailable.");
  return version;
};

const hasTrackedInsertion = (value: unknown, author: string): boolean => {
  if (Array.isArray(value))
    return value.some((entry) => hasTrackedInsertion(entry, author));
  if (value === null || typeof value !== "object") return false;
  if (
    "type" in value &&
    value.type === "insertion" &&
    "info" in value &&
    value.info !== null &&
    typeof value.info === "object" &&
    "author" in value.info &&
    value.info.author === author
  ) {
    return true;
  }
  return Object.values(value).some((entry) =>
    hasTrackedInsertion(entry, author),
  );
};

const openStories = async (page: Page, port: number) => {
  const sourceDocument = createEmptyDocument({ initialText: "Body seed" });
  const withHeader = createEmptyHeaderFooter(sourceDocument, "header", false);
  if (!withHeader) throw new TypeError("Could not create header fixture.");
  const document = createEmptyHeaderFooter(withHeader, "footer", false);
  if (!document) throw new TypeError("Could not create footer fixture.");
  const headerRId = setHeaderFooterText({
    document,
    position: "header",
    text: "Header seed",
  });
  const footerRId = setHeaderFooterText({
    document,
    position: "footer",
    text: "Footer seed",
  });
  const bytes = [...new Uint8Array(await createDocx(document))];

  await page.goto(`http://localhost:${port}/?session=canonical`);
  await page.waitForSelector(".layout-page");
  expect(await evaluateCanonicalLoad(page, bytes)).toBe(true);
  return { headerRId, footerRId, initial: await canonicalSnapshot(page) };
};

for (const adapter of adapters) {
  test(`page field menus edit the active story in ${adapter.name}`, async ({
    page,
  }) => {
    const { headerRId, footerRId, initial } = await openStories(
      page,
      adapter.port,
    );
    for (const [part, rId, label] of [
      ["header", headerRId, "Insert current page number"],
      ["footer", footerRId, "Insert total page count"],
    ] as const) {
      const slot = page
        .locator(`.layout-page-${part}[data-rid="${rId}"]`)
        .first();
      await slot.dblclick();
      const menu = page.locator(".hf-inline-editor");
      await expect(menu).toBeVisible();
      await page.keyboard.press("End");
      const version = await canonicalVersion(page);
      const options = menu.getByRole("button", { name: "Options" });
      await options.click();
      await menu.getByRole("button", { name: label }).click();
      expect(await canonicalVersion(page)).toBeGreaterThan(version);
      await expect(slot).toContainText("1");
      await options.click();
      await menu.getByRole("button", { name: `Close ${part} editing` }).click();
    }
    const current = await canonicalSnapshot(page);
    expect(current.document.package.document.content).toEqual(
      initial.document.package.document.content,
    );
    const saved = await page.evaluate(() =>
      globalThis.__folioCanonical?.save(),
    );
    if (!saved) throw new TypeError("Canonical save unavailable.");
    const reopened = await parseDocx(new Uint8Array(saved).buffer, {
      preloadFonts: false,
      detectVariables: false,
    });
    for (const [story, fieldType] of [
      [reopened.package.headers?.get(headerRId), "PAGE"],
      [reopened.package.footers?.get(footerRId), "NUMPAGES"],
    ] as const) {
      const paragraph = story?.content.at(0);
      expect(
        paragraph?.type === "paragraph" && paragraph.content,
      ).toContainEqual(
        expect.objectContaining({ type: "simpleField", fieldType }),
      );
    }
  });

  test(`canonical track changes control edits body, header and footer in ${adapter.name}`, async ({
    page,
  }) => {
    test.setTimeout(90_000);
    const { headerRId, footerRId, initial } = await openStories(
      page,
      adapter.port,
    );

    const trackChanges = page.getByRole("button", {
      name: "Toggle Track Changes",
      exact: true,
    });
    await expect(trackChanges).toBeVisible();
    await trackChanges.click();
    await expect(trackChanges).toHaveAttribute("aria-pressed", "true");

    const body = page.locator(".layout-page-content .layout-paragraph").first();
    await body.click();
    await page.keyboard.press("End");
    await page.keyboard.type(" body tracked");
    const bodyAfterTyping = await canonicalSnapshot(page);
    const bodyModel = bodyAfterTyping.document.package.document.content;
    expect(hasTrackedInsertion(bodyModel, "Folio User")).toBe(true);
    await page.keyboard.press(`${MODIFIER}+z`);
    expect(
      (await canonicalSnapshot(page)).document.package.document.content,
    ).toEqual(initial.document.package.document.content);
    await page.keyboard.press(`${MODIFIER}+Shift+z`);
    expect(
      (await canonicalSnapshot(page)).document.package.document.content,
    ).toEqual(bodyModel);

    const header = page.locator(".layout-page-header").first();
    await header.dblclick();
    await expect(page.locator(".hf-inline-editor")).toBeVisible();
    const headerEditor = page.locator(
      `.paged-editor__hidden-hf-pm [data-hf-r-id="${headerRId}"] .ProseMirror`,
    );
    await expect(headerEditor).toBeAttached();
    const headerVersion = await canonicalVersion(page);
    await page.keyboard.press("End");
    await page.keyboard.type(" header tracked");
    await expect(header).toContainText("header tracked");
    // Only a published canonical operation advances the shared journal version.
    expect(await canonicalVersion(page)).toBeGreaterThan(headerVersion);
    expect(
      hasTrackedInsertion(
        await page.evaluate(
          (rId) =>
            globalThis.__folioCanonical
              ?.snapshot()
              .document?.package.headers?.get(rId)?.content,
          headerRId,
        ),
        "Folio User",
      ),
    ).toBe(true);
    await page.keyboard.press(`${MODIFIER}+z`);
    await expect(header).not.toContainText("header tracked");
    await page.keyboard.press(`${MODIFIER}+Shift+z`);
    await expect(header).toContainText("header tracked");
    expect(
      (await canonicalSnapshot(page)).document.package.document.content,
    ).toEqual(bodyModel);
    await page.getByRole("button", { name: "Options", exact: false }).click();
    await page.getByRole("button", { name: "Close header editing" }).click();

    const footer = page
      .locator(`.layout-page-footer[data-rid="${footerRId}"]`)
      .first();
    // dblclick scrolls and retries actionability after the painter replaces slots on header close.
    await footer.dblclick();
    await expect(page.locator(".hf-inline-editor")).toBeVisible();
    const footerEditor = page.locator(
      `.paged-editor__hidden-hf-pm [data-hf-r-id="${footerRId}"] .ProseMirror`,
    );
    await expect(footerEditor).toBeAttached();
    const footerVersion = await canonicalVersion(page);
    await page.keyboard.press("End");
    await page.keyboard.type(" footer tracked");
    await expect(footer).toContainText("footer tracked");
    expect(await canonicalVersion(page)).toBeGreaterThan(footerVersion);
    expect(
      hasTrackedInsertion(
        await page.evaluate(
          (rId) =>
            globalThis.__folioCanonical
              ?.snapshot()
              .document?.package.footers?.get(rId)?.content,
          footerRId,
        ),
        "Folio User",
      ),
    ).toBe(true);
    await page.keyboard.press(`${MODIFIER}+z`);
    await expect(footer).not.toContainText("footer tracked");
    await page.keyboard.press(`${MODIFIER}+Shift+z`);
    await expect(footer).toContainText("footer tracked");
    const beforeSave = await canonicalSnapshot(page);
    expect(beforeSave.document.package.document.content).toEqual(bodyModel);

    const saved = await page.evaluate(() =>
      globalThis.__folioCanonical?.save(),
    );
    if (!saved) throw new TypeError("Canonical save unavailable.");
    const reopened = await parseDocx(new Uint8Array(saved).buffer, {
      preloadFonts: false,
      detectVariables: false,
    });
    expect(
      hasTrackedInsertion(reopened.package.document.content, "Folio User"),
    ).toBe(true);
    const savedHeader = reopened.package.headers?.get(headerRId);
    const savedFooter = reopened.package.footers?.get(footerRId);
    expect(savedHeader?.content).toEqual(
      expect.arrayContaining([expect.objectContaining({ type: "paragraph" })]),
    );
    expect(hasTrackedInsertion(savedHeader?.content, "Folio User")).toBe(true);
    expect(hasTrackedInsertion(savedFooter?.content, "Folio User")).toBe(true);
    // Parsed source captures are symbol properties outside the snapshot wire model.
    expect(
      JSON.parse(JSON.stringify(reopened.package.document.content)),
    ).toEqual(bodyModel);
  });
}
