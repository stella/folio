import type { Page } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  type AdapterFixture,
  ensureLiveView,
  expect,
  forEachAdapter,
} from "./parity-fixture";

/**
 * Typing over exactly the words a comment covers, in both hosts: directly the
 * comment goes with its words; tracking changes, it stays on the struck words
 * and the typed words follow its range, so accepting leaves it nothing to
 * cover and it goes.
 */

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const COMMENTED = "Please remit funds.";

const commentedPackage = async (): Promise<number[]> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${R}/comments" Target="comments.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${HEAD}<w:document xmlns:w="${W}"><w:body>` +
      "<w:p><w:r><w:t>Opening words</w:t></w:r></w:p>" +
      `<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>${COMMENTED}</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>` +
      "<w:p><w:r><w:t>Closing words</w:t></w:r></w:p>" +
      "</w:body></w:document>",
  );
  zip.set(
    "word/comments.xml",
    `${HEAD}<w:comments xmlns:w="${W}"><w:comment w:id="1" w:author="Reviewer" w:date="2024-01-01T00:00:00Z"><w:p><w:r><w:t>Check the account</w:t></w:r></w:p></w:comment></w:comments>`,
  );
  return [...new Uint8Array(await zip.generate())];
};

const CARD = { react: ".docx-comment-card", vue: ".comment-card" } as const;

const card = (page: Page, adapter: AdapterFixture) =>
  page.locator(`${CARD[adapter.name]}[data-comment-id="1"]`);

const load = async (page: Page, bytes: number[]): Promise<void> => {
  await page.evaluate((data) => window.__folioParity?.loadDocx(data), bytes);
  await ensureLiveView(page);
  await expect(page.locator(".layout-page").first()).toContainText(
    "Closing words",
  );
};

const open = async (page: Page, adapter: AdapterFixture): Promise<void> => {
  await page.goto(`${adapter.baseUrl}/?session=canonical`);
  await expect
    .poll(() => page.evaluate(() => window.__folioParity !== undefined), {
      timeout: 30_000,
    })
    .toBe(true);
  await load(page, await commentedPackage());
};

/** The saved body, the text between comment 1's range markers, and what follows its end. */
const saved = async (page: Page) => {
  const bytes = await page.evaluate(
    () => window.__folioParity?.saveDocx() ?? Promise.resolve([]),
  );
  const zip = await ZipArchive.read(Uint8Array.from(bytes).buffer);
  const body = (await zip.entry("word/document.xml")?.text()) ?? "";
  const comments = (await zip.entry("word/comments.xml")?.text()) ?? "";
  const [, inside = "", after = ""] =
    /<w:commentRangeStart w:id="1"\/>(.*?)<w:commentRangeEnd w:id="1"\/>(.*?)<\/w:p>/u.exec(
      body,
    ) ?? [];
  return { bytes, body, comments, inside, after };
};

/** Select exactly the commented words, as a drag over them does. */
const selectCommentedWords = async (page: Page): Promise<void> => {
  // "Opening words" is the first paragraph; the commented words open the second.
  const from = 1 + "Opening words".length + 2;
  await page.evaluate(
    ([start, end]) => globalThis.__folioCanonical?.select(start, end),
    [from, from + COMMENTED.length],
  );
  await expect
    .poll(() => page.evaluate(() => window.__folioParity?.getSelectedText()))
    .toBe(COMMENTED);
};

forEachAdapter(
  "typing over the words a comment covers removes the comment with them",
  async (adapter, { page }) => {
    await open(page, adapter);
    await selectCommentedWords(page);
    await page.keyboard.type("New words");
    await expect(page.locator(".layout-page").first()).toContainText(
      "New words",
    );

    const after = await saved(page);
    expect(after.comments).not.toContain("Check the account");
    expect(after.body).not.toContain('w:id="1"');
    expect(after.body).toContain("New words");
    await load(page, after.bytes);
    await expect(page.locator(".layout-page").first()).toContainText(
      "New words",
    );
    await expect(card(page, adapter)).toHaveCount(0);
  },
);

forEachAdapter(
  "typing over the words a comment covers while tracking keeps the comment on the struck words",
  async (adapter, { page }) => {
    await open(page, adapter);
    // React's toolbar names the toggle by its mode, Vue's by its action.
    await page
      .getByRole("button", { name: /^(?:Toggle )?Track Changes$/u })
      .first()
      .click();
    await selectCommentedWords(page);
    await page.keyboard.type("New words");
    await expect(page.locator(".layout-page").first()).toContainText(
      "New words",
    );

    const after = await saved(page);
    expect(after.comments).toContain("Check the account");
    // The comment keeps the struck words; the typed words follow its range.
    expect(after.inside).toMatch(/^<w:del\b[^>]*>.*<\/w:del>$/u);
    expect(after.inside).not.toContain("<w:ins");
    expect(after.inside.replace(/<[^>]+>/gu, "")).toBe(COMMENTED);
    expect(after.after).toMatch(/<w:ins\b[^>]*>.*New words.*<\/w:ins>/u);
    await load(page, after.bytes);
    await expect(card(page, adapter)).toBeVisible();

    // A replacement may pair its two halves under one id, so re-read after each.
    const firstSuggestion = () =>
      page.evaluate(() => globalThis.__folioCanonical?.suggestionIds()?.at(0));
    expect(await firstSuggestion()).toBeDefined();
    for (
      let id = await firstSuggestion();
      id !== undefined;
      id = await firstSuggestion()
    ) {
      expect(
        await page.evaluate(
          (suggestionId) =>
            globalThis.__folioCanonical?.resolveSuggestion(
              suggestionId,
              "accept",
            ),
          id,
        ),
      ).toBe(true);
    }
    const accepted = await saved(page);
    expect(accepted.comments).not.toContain("Check the account");
    expect(accepted.body).not.toContain('w:id="1"');
    expect(accepted.body).not.toContain("<w:del");
    expect(accepted.body).not.toContain("<w:ins");
    expect(accepted.body).toContain("New words");
    await expect(card(page, adapter)).toHaveCount(0);
  },
);
