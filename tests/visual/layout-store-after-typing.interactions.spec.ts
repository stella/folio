import { expect, type Page } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

import { createDocx } from "../../packages/core/src/docx/rezip";
import type { Document } from "../../packages/core/src/types/document";
import type {} from "../parity/canonicalBridge";
import { reactPort, select } from "../parity/canonicalInteractionAssertions";
import type {} from "../parity/canonicalRoomBridge";
import { test } from "../parity/canonicalTest";
import { drawnWhen } from "./drawnSelection";

const PEER_OVERLAY =
  '[data-testid="selection-overlay"]:has(+ [data-peer]:not([class*="folio-remote"]))';

const PEER_SELECTION_ADAPTER = {
  caret: "[data-folio-caret-rect]",
  selection: '[data-testid="selection-overlay"] [data-folio-selection-rect]',
  layers: {
    peerSelection: `${PEER_OVERLAY} [data-folio-selection-rect]`,
  },
} as const;

const JOIN_TIMEOUT = 30_000;

const twoParagraphDoc = (first: string, second: string): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "10000001",
          content: [{ type: "run", content: [{ type: "text", text: first }] }],
        },
        {
          type: "paragraph",
          paraId: "10000002",
          content: [{ type: "run", content: [{ type: "text", text: second }] }],
        },
      ],
    },
  },
});

const manyParagraphDoc = (count: number): Document => ({
  package: {
    document: {
      content: Array.from({ length: count }, (_, index) => ({
        type: "paragraph" as const,
        paraId: String(20_000_000 + index),
        content: [
          {
            type: "run" as const,
            content: [{ type: "text" as const, text: `Line ${index + 1}` }],
          },
        ],
      })),
    },
  },
});

const loadCanonicalDoc = async (
  page: Page,
  doc: Document,
  expectedText: string,
): Promise<void> => {
  const bytes = [...new Uint8Array(await createDocx(doc))];
  await page.goto(`http://localhost:${reactPort}/?session=canonical`);
  await page.waitForSelector(".layout-page");
  expect(
    await page.evaluate(
      (data) => globalThis.__folioCanonical?.loadAnySession(data),
      bytes,
    ),
  ).toBe(true);
  await expect(page.locator(".layout-page").first()).toContainText(
    expectedText,
  );
  await page.evaluate(() => {
    globalThis.__folioPlayground
      ?.getEditorRef()
      ?.ensureEditorView({ focus: true });
  });
  await page.waitForFunction(
    () =>
      !!globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView(),
    undefined,
    { timeout: 10_000 },
  );
};

const renderedLineBox = (page: Page, text: string) =>
  page.evaluate((needle) => {
    const pages = document.querySelectorAll(".layout-page");
    for (const pageEl of pages) {
      const walker = document.createTreeWalker(pageEl, NodeFilter.SHOW_TEXT);
      let node = walker.nextNode();
      while (node) {
        const value = node.textContent ?? "";
        const offset = value.indexOf(needle);
        if (offset !== -1) {
          const range = document.createRange();
          range.setStart(node, offset);
          range.setEnd(node, offset + needle.length);
          const rect = range.getBoundingClientRect();
          if (rect.width > 0 && rect.height > 0) {
            return {
              left: rect.left,
              top: rect.top,
              right: rect.right,
              bottom: rect.bottom,
            };
          }
        }
        node = walker.nextNode();
      }
    }
    return null;
  }, text);

const activeParagraphText = (page: Page): Promise<string> =>
  page.evaluate(() => {
    const view = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    if (!view) return "";
    return view.state.selection.$from.parent.textContent;
  });

const seedRoomDocument = async (
  lines: readonly string[],
): Promise<number[]> => {
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  const paragraphs = lines
    .map((text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`)
    .join("");
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}"><w:body>${paragraphs}</w:body></w:document>`,
  );
  return [...new Uint8Array(await zip.generate())];
};

test.describe("ref-backed layout store stays current after typing", () => {
  test("click hit-testing uses updated layout after same-page typing", async ({
    page,
  }) => {
    await loadCanonicalDoc(
      page,
      twoParagraphDoc("First line", "Second target line"),
      "Second target line",
    );

    const beforeBox = await renderedLineBox(page, "Second target line");
    expect(beforeBox).not.toBeNull();

    // Place caret at the start of paragraph 1 and push paragraph 2 down without adding a page.
    await select(page, 1, 1);
    for (let i = 0; i < 6; i += 1) {
      await page.keyboard.press("Enter");
    }
    await page.keyboard.type("Pushed");

    await expect(page.locator(".layout-page")).toHaveCount(1);

    let afterBox = await renderedLineBox(page, "Second target line");
    await expect
      .poll(async () => {
        afterBox = await renderedLineBox(page, "Second target line");
        return (afterBox?.top ?? 0) - (beforeBox?.top ?? 0);
      })
      .toBeGreaterThan(60);

    // Click directly on the moved second paragraph; hitTest must read the updated layout refs.
    expect(afterBox).not.toBeNull();
    const clickX = (afterBox!.left + afterBox!.right) / 2;
    const clickY = (afterBox!.top + afterBox!.bottom) / 2;
    await page.mouse.click(clickX, clickY);

    await expect
      .poll(() => activeParagraphText(page))
      .toBe("Second target line");
  });

  test("comment anchor card moves down with paragraph after same-page typing", async ({
    page,
  }) => {
    // Wide viewport so CommentsSidebar renders in column mode (anchored beside text, not drawer).
    await page.setViewportSize({ width: 1600, height: 900 });
    await loadCanonicalDoc(
      page,
      twoParagraphDoc("Opening paragraph", "Anchored clause"),
      "Anchored clause",
    );

    expect(
      await page.evaluate(() =>
        globalThis.__folioCanonical?.suggestBlockComment(
          "anchor-test",
          "10000002",
          "Check clause wording.",
        ),
      ),
    ).toEqual({ applied: ["anchor-test"], skipped: [] });
    expect(
      await page.evaluate(() =>
        globalThis.__folioCanonical?.resolveSuggestion("anchor-test", "accept"),
      ),
    ).toBe(true);

    const card = page.locator(".docx-comment-card", {
      hasText: "Check clause wording.",
    });
    await expect(card).toHaveCount(1);
    // Wait for initial sidebar card positioning (column mode, not drawer).
    await expect
      .poll(async () =>
        page
          .locator('[aria-label="Comments"]')
          .getAttribute("data-folio-scroll"),
      )
      .toBeNull();
    await page.waitForTimeout(450);

    const readCardTop = () =>
      card.evaluate((el) => el.getBoundingClientRect().top);

    const beforeCardTop = await readCardTop();
    expect(beforeCardTop).toBeGreaterThan(0);
    const beforeLineTop =
      (await renderedLineBox(page, "Anchored clause"))?.top ?? 0;

    // Click the first paragraph to focus the editor, then type enough text to wrap it onto multiple lines on the same page.
    const openingBox = await renderedLineBox(page, "Opening paragraph");
    expect(openingBox).not.toBeNull();
    await page.mouse.click(
      (openingBox!.left + openingBox!.right) / 2,
      (openingBox!.top + openingBox!.bottom) / 2,
    );
    await expect
      .poll(() => activeParagraphText(page))
      .toBe("Opening paragraph");
    await page.keyboard.insertText(
      "Additional text that wraps across several lines. ".repeat(14),
    );
    await expect(page.locator(".layout-page")).toHaveCount(1);

    await expect
      .poll(async () => {
        const afterLineTop =
          (await renderedLineBox(page, "Anchored clause"))?.top ?? 0;
        return afterLineTop - beforeLineTop;
      })
      .toBeGreaterThan(80);

    const afterLineTop =
      (await renderedLineBox(page, "Anchored clause"))?.top ?? 0;
    const lineDelta = afterLineTop - beforeLineTop;

    await expect
      .poll(async () => (await readCardTop()) - beforeCardTop)
      .toBeGreaterThan(lineDelta * 0.5);
  });

  test("remote selection overlay follows peer line after local same-page typing", async ({
    context,
  }, testInfo) => {
    test.setTimeout(90_000);
    const lines = ["Marked", "Between", "Elsewhere"];
    await context.addInitScript(
      (seed) => {
        globalThis.__folioCanonicalRoomSeed = seed;
      },
      await seedRoomDocument(lines),
    );
    const room = `layout-store-${testInfo.testId}-${Date.now()}`;
    const url = `http://localhost:${reactPort}/?collaboration=1#${room}`;

    const openRoomTab = async (): Promise<Page> => {
      const tab = await context.newPage();
      await tab.goto(url);
      await tab.waitForFunction(
        () => globalThis.__folioCanonicalRoom?.editable() === true,
        undefined,
        { timeout: JOIN_TIMEOUT },
      );
      await expect(tab.locator(".layout-page").first()).toContainText(
        "Elsewhere",
        {
          timeout: JOIN_TIMEOUT,
        },
      );
      return tab;
    };

    const own = await openRoomTab();
    const peer = await openRoomTab();

    const peerStart = await peer.evaluate(
      () => globalThis.__folioCanonicalRoom?.paragraphStart(2) ?? null,
    );
    expect(peerStart).not.toBeNull();
    await select(peer, peerStart!, peerStart! + "Elsewhere".length);

    const before = await drawnWhen(own, PEER_SELECTION_ADAPTER, {
      line: { text: "Elsewhere" },
      what: "peer selection on Elsewhere before typing",
      holds: (drawn) => {
        const boxes = drawn.layers["peerSelection"] ?? [];
        return (
          boxes.length === 1 &&
          boxes[0]!.top < drawn.line.bottom &&
          boxes[0]!.bottom > drawn.line.top
        );
      },
    });
    const beforeOverlayTop = before.layers["peerSelection"]![0]!.top;

    // Type 6 newlines at the start of paragraph 1 on `own` without changing page count.
    const ownStart = await own.evaluate(
      () => globalThis.__folioCanonicalRoom?.paragraphStart(0) ?? null,
    );
    expect(ownStart).not.toBeNull();
    await select(own, ownStart!, ownStart!);
    for (let i = 0; i < 6; i += 1) {
      await own.keyboard.press("Enter");
    }
    await own.keyboard.type("Shifted");
    await expect(own.locator(".layout-page")).toHaveCount(1);

    const after = await drawnWhen(own, PEER_SELECTION_ADAPTER, {
      line: { text: "Elsewhere" },
      what: "peer selection tracks shifted Elsewhere line",
      holds: (drawn) => {
        const boxes = drawn.layers["peerSelection"] ?? [];
        return (
          boxes.length === 1 &&
          boxes[0]!.top - beforeOverlayTop > 60 &&
          boxes[0]!.top < drawn.line.bottom &&
          boxes[0]!.bottom > drawn.line.top
        );
      },
    });
    expect(
      after.layers["peerSelection"]![0]!.top - beforeOverlayTop,
    ).toBeGreaterThan(60);

    await peer.close();
    await own.close();
  });

  test("zoom scales page geometry and keeps caret aligned after typing", async ({
    page,
  }) => {
    await loadCanonicalDoc(
      page,
      twoParagraphDoc("Zoom target", "Second line"),
      "Zoom target",
    );

    await select(page, 1, 1);
    await page.keyboard.type("Typed ");
    await expect(page.locator(".layout-page").first()).toContainText(
      "Typed Zoom target",
    );

    const readPageWidth = () =>
      page.evaluate(
        () =>
          document.querySelector(".layout-page")?.getBoundingClientRect()
            .width ?? 0,
      );

    const widthAt100 = await readPageWidth();
    expect(widthAt100).toBeGreaterThan(400);

    await page.evaluate(() => {
      globalThis.__folioPlayground?.getEditorRef()?.setZoom(1.5);
    });

    await expect.poll(readPageWidth).toBeGreaterThan(widthAt100 * 1.4);

    const lineAt150 = await renderedLineBox(page, "Typed Zoom target");
    const caretAt150 = await page
      .locator("[data-folio-caret-rect]")
      .first()
      .boundingBox();
    expect(lineAt150).not.toBeNull();
    expect(caretAt150).not.toBeNull();
    expect(caretAt150!.y).toBeLessThan(lineAt150!.bottom + 2);
    expect(caretAt150!.y + caretAt150!.height).toBeGreaterThan(
      lineAt150!.top - 2,
    );

    await page.evaluate(() => {
      globalThis.__folioPlayground?.getEditorRef()?.setZoom(1);
    });
    await expect.poll(readPageWidth).toBeLessThan(widthAt100 * 1.05);
  });

  test("page count change updates rendered pages when typing crosses a page boundary and back", async ({
    page,
  }) => {
    // 20 short lines fit comfortably on page 1; pressing Enter pushes overflow onto page 2.
    await loadCanonicalDoc(page, manyParagraphDoc(20), "Line 20");
    await expect(page.locator(".layout-page")).toHaveCount(1);

    await select(page, 1, 1);
    for (let i = 0; i < 10; i += 1) {
      await page.keyboard.press("Enter");
    }

    await expect(page.locator(".layout-page")).toHaveCount(2, {
      timeout: 10_000,
    });

    for (let i = 0; i < 10; i += 1) {
      await page.keyboard.press("Backspace");
    }

    await expect(page.locator(".layout-page")).toHaveCount(1, {
      timeout: 10_000,
    });
  });
});
