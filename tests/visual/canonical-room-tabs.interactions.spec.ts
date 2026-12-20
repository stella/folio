import { type BrowserContext, expect, type Page, test } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

import { createDocx } from "../../packages/core/src/docx/rezip";
import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import { createEmptyHeaderFooter } from "../../packages/core/src/utils/headerFooter";
import type {} from "../parity/canonicalBridge";
import {
  reactPort,
  select,
  vuePort,
} from "../parity/canonicalInteractionAssertions";
import type {} from "../parity/canonicalRoomBridge";

/*
 * Two tabs of one browser share a canonical room through the playgrounds'
 * `?collaboration=1` demo: the Web Lock leader, the BroadcastChannel and the
 * room's real IndexedDB journal. The tabs share one browser context, so they
 * share the origin's locks, channels and databases, and nothing else.
 */

const adapters = [
  { name: "React", port: reactPort },
  { name: "Vue", port: vuePort },
] as const;

const JOIN_TIMEOUT = 30_000;

const roomBridge = (page: Page) =>
  page.evaluate(() => {
    const bridge = globalThis.__folioCanonicalRoom;
    return bridge === undefined
      ? null
      : {
          ...bridge.status(),
          editable: bridge.editable(),
          document: bridge.document(),
          comments: bridge.comments(),
        };
  });

/** Open the room in a new tab and wait until its editor takes local edits. */
const openTab = async (context: BrowserContext, url: string) => {
  const page = await context.newPage();
  await page.goto(url);
  await waitJoined(page);
  return page;
};

const waitJoined = async (page: Page) => {
  await expect
    .poll(async () => (await roomBridge(page))?.editable ?? false, {
      timeout: JOIN_TIMEOUT,
    })
    .toBe(true);
};

/** Every tab holds the same body and comments; returns that document. */
const expectConverged = async (pages: readonly Page[]) => {
  let converged: string | null = null;
  await expect
    .poll(
      async () => {
        const documents = await Promise.all(
          pages.map(async (page) => (await roomBridge(page))?.document),
        );
        const [first] = documents;
        converged = typeof first === "string" ? first : null;
        return (
          converged !== null &&
          documents.every((document) => document === converged)
        );
      },
      { timeout: JOIN_TIMEOUT },
    )
    .toBe(true);
  if (converged === null) throw new Error("The tabs hold no document.");
  return converged as string;
};

const paragraphStart = async (page: Page, index: number) => {
  const position = await page.evaluate(
    (paragraph) =>
      globalThis.__folioCanonicalRoom?.paragraphStart(paragraph) ?? null,
    index,
  );
  if (position === null) throw new Error(`No paragraph ${index}.`);
  return position;
};

/** Type `text` with the keyboard at the start of paragraph `index`. */
const typeAt = async (page: Page, index: number, text: string) => {
  await select(page, await paragraphStart(page, index));
  await page.keyboard.type(text);
};

const leaderOf = async (pages: readonly Page[]) => {
  for (const page of pages)
    if ((await roomBridge(page))?.leading === true) return page;
  return undefined;
};

for (const adapter of adapters) {
  test(`two tabs of a canonical room converge through its journal [${adapter.name}]`, async ({
    context,
  }, testInfo) => {
    test.setTimeout(180_000);
    const room = `room-${adapter.name.toLowerCase()}-${testInfo.testId}-${Date.now()}`;
    const url = `http://localhost:${adapter.port}/?collaboration=1#${room}`;

    // The first tab seeds the room and leads it; the second joins.
    const first = await openTab(context, url);
    const second = await openTab(context, url);
    expect((await roomBridge(first))?.leading).toBe(true);
    expect((await roomBridge(second))?.leading).toBe(false);
    await expectConverged([first, second]);

    // Each tab sees the other's selection.
    await expect
      .poll(() => first.locator("[data-peer]").count(), {
        timeout: JOIN_TIMEOUT,
      })
      .toBeGreaterThan(0);

    // Typing in both tabs, in separate paragraphs, at once.
    await Promise.all([typeAt(first, 0, "alpha "), typeAt(second, 1, "beta ")]);
    const typed = await expectConverged([first, second]);
    expect(typed).toContain("alpha ");
    expect(typed).toContain("beta ");

    // A tracked change: the second tab suggests.
    expect(
      await second.evaluate(
        () => globalThis.__folioCanonical?.setMode("suggesting") ?? false,
      ),
    ).toBe(true);
    await typeAt(second, 1, "suggested ");
    const suggested = await expectConverged([first, second]);
    expect(suggested).toContain("suggested ");
    expect(suggested).toContain('"type":"insertion"');

    // A comment in the first tab, a reply to it in the second.
    const start = await paragraphStart(first, 0);
    const commentId = await first.evaluate(
      ({ from, to }) =>
        globalThis.__folioCanonicalRoom?.comment(from, to, "A comment") ?? null,
      { from: start, to: start + "alpha".length },
    );
    expect(commentId).not.toBeNull();
    await expect
      .poll(async () => (await roomBridge(second))?.comments?.length ?? 0, {
        timeout: JOIN_TIMEOUT,
      })
      .toBe(1);
    const replyId = await second.evaluate(
      (parentId) =>
        globalThis.__folioCanonicalRoom?.reply(parentId, "A reply") ?? null,
      commentId ?? -1,
    );
    expect(replyId).not.toBeNull();
    await expectConverged([first, second]);
    for (const page of [first, second]) {
      const comments = (await roomBridge(page))?.comments ?? [];
      expect(comments).toHaveLength(2);
      expect(comments).toEqual(
        expect.arrayContaining([
          { id: commentId, parentId: null, author: "Room tester", done: false },
          {
            id: replyId,
            parentId: commentId,
            author: "Room tester",
            done: false,
          },
        ]),
      );
    }

    // A reloaded tab rejoins as the same actor and catches up.
    const beforeReload = await expectConverged([first, second]);
    await second.reload();
    await waitJoined(second);
    expect(await expectConverged([first, second])).toBe(beforeReload);
    await typeAt(second, 1, "again ");
    expect(await expectConverged([first, second])).toContain("again ");

    // The leader closes: the other tab takes over from the journal.
    const leader = await leaderOf([first, second]);
    if (leader === undefined) throw new Error("The room has no leader.");
    const survivor = leader === first ? second : first;
    await leader.close();
    await expect
      .poll(async () => (await roomBridge(survivor))?.leading ?? false, {
        timeout: JOIN_TIMEOUT,
      })
      .toBe(true);
    await waitJoined(survivor);
    await typeAt(survivor, 0, "after ");
    // A tab that joins now sees only what the room sequenced and stored.
    const witness = await openTab(context, url);
    const afterHandover = await expectConverged([survivor, witness]);
    expect(afterHandover).toContain("after ");

    // With every tab closed, a new tab rebuilds the room from IndexedDB.
    await survivor.close();
    await witness.close();
    const reopened = await openTab(context, url);
    expect((await roomBridge(reopened))?.leading).toBe(true);
    expect(await expectConverged([reopened])).toBe(afterHandover);
    expect((await roomBridge(reopened))?.notice).toBeUndefined();
    await reopened.close();
  });
}

/** A body paragraph with a footnote reference, the footnote and a header. */
const storyDocument = async () => {
  const source = createEmptyDocument({ initialText: "Body seed" });
  const document = createEmptyHeaderFooter(source, "header", false);
  if (!document) throw new TypeError("Could not create the header.");
  const headers = document.package.headers;
  const headerRId = [...(headers?.keys() ?? [])].at(0);
  const header = headerRId === undefined ? undefined : headers?.get(headerRId);
  if (!headers || headerRId === undefined || !header)
    throw new TypeError("Expected a header.");
  headers.set(headerRId, {
    ...header,
    content: [
      {
        type: "paragraph",
        content: [
          { type: "run", content: [{ type: "text", text: "Header seed" }] },
        ],
      },
    ],
  });
  const body = document.package.document.content.at(0);
  if (body?.type !== "paragraph")
    throw new TypeError("Expected a body paragraph.");
  body.content.push({
    type: "run",
    content: [{ type: "footnoteRef", id: 1 }],
  });
  document.package.footnotes = [
    {
      type: "footnote",
      id: 1,
      content: [
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "Footnote seed" }] },
          ],
        },
      ],
    },
  ];
  return { bytes: [...new Uint8Array(await createDocx(document))], headerRId };
};

/** Open the footnote's editor in `page`; returns its ProseMirror. */
const openFootnote = async (page: Page) => {
  const reference = page
    .locator('[data-note-kind="footnote"][data-note-id="1"]')
    .first();
  await expect(reference).toBeVisible({ timeout: JOIN_TIMEOUT });
  await reference.dblclick();
  const editor = page
    .locator(
      'aside[aria-label="Footnotes"], aside[aria-label="Endnotes"], .docx-editor-vue__note-editor',
    )
    .locator('[data-note-kind="footnote"][data-note-id="1"] .ProseMirror');
  await expect(editor).toBeVisible();
  return editor;
};

/**
 * Open the header's editor in `page`; returns its ProseMirror once it has
 * focus. The editor takes focus over the frames after it opens, so a key
 * pressed before then reaches another editor.
 */
const openHeader = async (page: Page, rId: string) => {
  const painted = page.locator(".layout-page-header").first();
  await expect(painted).toBeVisible({ timeout: JOIN_TIMEOUT });
  await painted.dblclick();
  await expect(page.locator(".hf-inline-editor")).toBeVisible();
  const editor = page.locator(`[data-hf-r-id="${rId}"] .ProseMirror`);
  await expect(editor).toBeFocused();
  return editor;
};

for (const adapter of adapters) {
  test(`open note and header editors keep their caret when a peer types ahead of it [${adapter.name}]`, async ({
    context,
  }, testInfo) => {
    test.setTimeout(120_000);
    const { bytes, headerRId } = await storyDocument();
    await context.addInitScript((seed) => {
      globalThis.__folioCanonicalRoomSeed = seed;
    }, bytes);
    const room = `stories-${adapter.name.toLowerCase()}-${testInfo.testId}-${Date.now()}`;
    const url = `http://localhost:${adapter.port}/?collaboration=1#${room}`;
    const first = await openTab(context, url);
    const second = await openTab(context, url);
    await expectConverged([first, second]);

    // The first tab's caret sits at the end of its footnote; the second tab
    // types at the start of the same footnote, ahead of that caret.
    const firstNote = await openFootnote(first);
    const secondNote = await openFootnote(second);
    await firstNote.click();
    await first.keyboard.press("End");
    await secondNote.click();
    await second.keyboard.press("Home");
    await second.keyboard.type("Remote ");
    await expect(secondNote).toContainText("Remote Footnote seed");
    await expect(firstNote).toContainText("Remote Footnote seed", {
      timeout: JOIN_TIMEOUT,
    });
    // The first tab's caret moved over the peer's text: typing goes on at the
    // end of the note, without placing the caret again.
    await first.keyboard.type(" local");
    await expect(firstNote).toContainText("Remote Footnote seed local");
    await expect(secondNote).toContainText("Remote Footnote seed local", {
      timeout: JOIN_TIMEOUT,
    });

    // The same in the header both tabs open.
    const firstHeader = await openHeader(first, headerRId);
    await first.keyboard.press("End");
    const secondHeader = await openHeader(second, headerRId);
    await second.keyboard.press("Home");
    await second.keyboard.type("Remote ");
    await expect(secondHeader).toContainText("Remote Header seed");
    await expect(firstHeader).toContainText("Remote Header seed", {
      timeout: JOIN_TIMEOUT,
    });
    await first.keyboard.type(" local");
    await expect(firstHeader).toContainText("Remote Header seed local");
    await expect(secondHeader).toContainText("Remote Header seed local", {
      timeout: JOIN_TIMEOUT,
    });

    await expectConverged([first, second]);
    expect((await roomBridge(first))?.notice).toBeUndefined();
    expect((await roomBridge(second))?.notice).toBeUndefined();
  });
}

const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const RELATIONSHIPS_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const paragraphXml = (text: string): string =>
  `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

const tableXml = (width: number, content: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="${String(width)}" w:type="dxa"/><w:jc w:val="center"/></w:tblPr><w:tblGrid><w:gridCol w:w="${String(width)}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${String(width)}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

/** A table whose cell holds text, a centred nested table and more text. */
const nestedTableDocument = async (): Promise<number[]> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RELATIONSHIPS_NS}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  const table = tableXml(
    6000,
    `${paragraphXml("Outer")}${tableXml(4000, paragraphXml("Nested"))}${paragraphXml("Below")}`,
  );
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${WORD_NS}"><w:body>${paragraphXml("Before")}${table}${paragraphXml("After")}</w:body></w:document>`,
  );
  return [...new Uint8Array(await zip.generate())];
};

type Box = { left: number; right: number; top: number; bottom: number };

/** A peer's drawn caret and highlights, and the painted `text`, in viewport pixels. */
const peerSelection = (page: Page, text: string) =>
  page.evaluate((painted) => {
    const boxOf = (element: Element): Box => {
      const { left, right, top, bottom } = element.getBoundingClientRect();
      return { left, right, top, bottom };
    };
    const label = document.querySelector(
      ".folio-remote-selection-label, [data-peer]:not([class*='folio-remote'])",
    );
    // React draws a peer in an overlay of its own, right before its label.
    const overlay =
      label?.previousElementSibling?.matches(
        '[data-testid="selection-overlay"]',
      ) === true
        ? label.previousElementSibling
        : undefined;
    const drawn = (vue: string, react: string): Box[] =>
      [
        ...(overlay
          ? overlay.querySelectorAll(react)
          : document.querySelectorAll(vue)),
      ].map(boxOf);
    const run = [...document.querySelectorAll(".layout-page span")].find(
      (element) =>
        element.childElementCount === 0 && element.textContent === painted,
    );
    return {
      carets: drawn(".folio-remote-selection-caret", '[data-testid="caret"]'),
      highlights: drawn(
        ".folio-remote-selection-rect",
        '[data-testid^="selection-rect-"]',
      ),
      text: run ? boxOf(run) : null,
    };
  }, text);

for (const adapter of adapters) {
  test(`a peer's caret and highlight show in a table cell and a nested one [${adapter.name}]`, async ({
    context,
  }, testInfo) => {
    test.setTimeout(120_000);
    await context.addInitScript(
      (seed) => {
        globalThis.__folioCanonicalRoomSeed = seed;
      },
      await nestedTableDocument(),
    );
    const room = `cells-${adapter.name.toLowerCase()}-${testInfo.testId}-${Date.now()}`;
    const url = `http://localhost:${adapter.port}/?collaboration=1#${room}`;
    const first = await openTab(context, url);
    const second = await openTab(context, url);
    await expectConverged([first, second]);

    for (const [index, text] of ["Before", "Outer", "Nested"].entries()) {
      const start = await paragraphStart(second, index);
      await select(second, start);
      await expect
        .poll(
          async () => {
            const { carets, text: run } = await peerSelection(first, text);
            return carets.some(
              (caret) =>
                run !== null &&
                Math.abs(caret.left - run.left) <= 2 &&
                caret.top < run.bottom &&
                caret.bottom > run.top,
            );
          },
          { message: `caret in ${text}`, timeout: JOIN_TIMEOUT },
        )
        .toBe(true);

      await select(second, start, start + text.length);
      await expect
        .poll(
          async () => {
            const { highlights, text: run } = await peerSelection(first, text);
            return highlights.some(
              (highlight) =>
                run !== null &&
                Math.abs(highlight.left - run.left) <= 2 &&
                Math.abs(highlight.right - run.right) <= 2 &&
                highlight.top < run.bottom &&
                highlight.bottom > run.top,
            );
          },
          { message: `highlight over ${text}`, timeout: JOIN_TIMEOUT },
        )
        .toBe(true);
    }
  });
}
