/**
 * Interaction (behaviour) regression tests for the folio editor.
 *
 * These complement `rendering.spec.ts` (pixel baselines): they assert document
 * CONTENT and live editor STATE — never screenshots — so they are stable across
 * machines and run in CI. They exercise exactly the flows the headless refactor
 * moved through (`@stll/folio-core` managers + thin `@stll/folio-react` hook
 * bindings): typing + grouped undo, find, table row/column edits, header/footer
 * editing, image resize, and zoom.
 *
 * Assertions read the live ProseMirror document and the imperative
 * `DocxEditorRef` via the playground's `window.__folioPlayground` test hook.
 */

import { expect, test } from "@playwright/test";
import type { Locator, Page } from "@playwright/test";

import { parseDocx } from "../../packages/core/src/docx/parser";
import { createDocx } from "../../packages/core/src/docx/rezip";
import { getDocumentText } from "../../packages/core/src/docx/storyPlainText";
import type {
  ParagraphContent,
  Run,
} from "../../packages/core/src/types/document";
import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import { PLAYGROUND_ERROR_STATUS_SELECTOR } from "../../packages/playground/src/playgroundStatus";
import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";
import { readEditorReadinessState } from "../../parity/editorReadiness";
import { canonicalLoadFixture } from "../parity/canonicalLoadFixture";
import { revealTool } from "../support/editorToolbar";

declare global {
  var __folioPlayground:
    { getEditorRef: () => DocxEditorRef | null } | undefined;
}

const isMac = process.platform === "darwin";
const MOD = isMac ? "Meta" : "Control";

/** Mount a fixture and force the (deferred) editor view to materialise. */
async function mountFixture(
  page: Page,
  fixture: string,
  {
    session,
    mode,
  }: { session?: "canonical"; mode?: "editing" | "suggesting" } = {},
): Promise<void> {
  const engine = session === undefined ? "" : `session=${session}&`;
  const editing = mode === undefined ? "" : `mode=${mode}&`;
  await page.goto(`/?${engine}${editing}file=${encodeURIComponent(fixture)}`);
  await page.waitForSelector('[data-testid="folio-editor"]', {
    timeout: 15_000,
  });
  await page.waitForFunction(
    () => document.querySelectorAll(".layout-page").length >= 1,
  );
  await page.evaluate(async () => {
    await document.fonts.ready;
  });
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
  await page.waitForTimeout(250);
}

/** Live ProseMirror document text. */
function docText(page: Page): Promise<string> {
  return page.evaluate(
    () =>
      globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView()
        ?.state.doc.textContent ?? "",
  );
}

/** Count ProseMirror nodes by type name in the live document. */
function countNodes(page: Page, typeName: string): Promise<number> {
  return page.evaluate((name) => {
    const view = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    let n = 0;
    view?.state.doc.descendants((node) => {
      if (node.type.name === name) n += 1;
      return true;
    });
    return n;
  }, typeName);
}

/** Cells in the first table row (column count). */
function firstRowCellCount(page: Page): Promise<number> {
  return page.evaluate(() => {
    const view = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    let cells = 0;
    let done = false;
    view?.state.doc.descendants((node) => {
      if (done) return false;
      if (node.type.name === "tableRow") {
        node.descendants((child) => {
          if (
            child.type.name === "tableCell" ||
            child.type.name === "tableHeader"
          )
            cells += 1;
          return false;
        });
        done = true;
        return false;
      }
      return true;
    });
    return cells;
  });
}

for (const session of ["canonical"] as const) {
  test(`showcase document loads from the recording URL and playground control (${session} session)`, async ({
    page,
  }) => {
    await page.goto(`/?session=${session}&showcase`);
    await expect(page.locator(".pg-filename")).toHaveText(
      "folio-showcase.docx",
    );
    await expect(page.getByRole("status")).toHaveText("1 of 5");
    // The title is painted on the first page; the editable body view may hold
    // the same text off screen.
    await expect(
      page
        .locator(".layout-page")
        .first()
        .getByText("MASTER SERVICES AGREEMENT", { exact: true }),
    ).toBeVisible();

    await page.goto(`/?session=${session}`);
    await page.getByRole("button", { name: "Showcase", exact: true }).click();
    await expect(page.locator(".pg-filename")).toHaveText(
      "folio-showcase.docx",
    );
    await expect(page.getByRole("status")).toHaveText("1 of 5");
  });
}

test("fixture load failures expose a machine-readable error state", async ({
  page,
}) => {
  await page.goto("/?file=missing-parity-fixture.docx");

  await expect(page.locator(PLAYGROUND_ERROR_STATUS_SELECTOR)).toHaveText(
    "Fixture not found: missing-parity-fixture.docx",
  );
  const readiness = await page.evaluate(readEditorReadinessState, {
    playgroundErrorSelector: PLAYGROUND_ERROR_STATUS_SELECTOR,
    readySelector: ".layout-page",
  });
  expect(readiness).toEqual({
    type: "error",
    message: "Fixture not found: missing-parity-fixture.docx",
  });
});

/** Place the caret inside the first painted table cell and open its menu. */
async function openTableCellMenu(page: Page): Promise<Locator> {
  const cell = page.locator(".layout-table-cell").first();
  await cell.scrollIntoViewIfNeeded();
  const box = await cell.boundingBox();
  if (!box) throw new Error("no painted table cell");
  const cx = box.x + box.width / 2;
  const cy = box.y + box.height / 2;
  await page.mouse.click(cx, cy);
  await page.mouse.click(cx, cy, { button: "right" });
  const menu = page.locator('[role="menu"][aria-label="Text editing menu"]');
  await menu.waitFor({ state: "visible", timeout: 5000 });
  return menu;
}

test.describe("selection", () => {
  test("select all repaints as virtualized pages enter the viewport", async ({
    page,
  }) => {
    await mountFixture(page, "performance-1500-paragraphs.docx");
    await page
      .locator(".layout-page-content .layout-paragraph")
      .first()
      .click();
    await page.keyboard.press(`${MOD}+a`);

    // The selection spans the document: from its first paragraph's text to
    // its last one's, as the host reads it.
    const selection = await page.evaluate(() => {
      const ref = globalThis.__folioPlayground?.getEditorRef();
      const blocks = ref?.getDocument()?.package.document.content ?? [];
      const texts = blocks
        .map((block) =>
          block.type === "paragraph"
            ? block.content
                .flatMap((item) =>
                  item.type === "run"
                    ? item.content.flatMap((part) =>
                        part.type === "text" ? [part.text] : [],
                      )
                    : [],
                )
                .join("")
            : "",
        )
        .filter((text) => text.trim() !== "");
      return {
        selected: ref?.getSelectionText().trim() ?? "",
        first: texts.at(0)?.trim() ?? null,
        last: texts.at(-1)?.trim() ?? null,
      };
    });
    expect(selection.first).not.toBeNull();
    expect(selection.last).not.toBeNull();
    expect(selection.selected.startsWith(selection.first ?? "")).toBe(true);
    expect(selection.selected.endsWith(selection.last ?? "")).toBe(true);

    const pageCount = await page.locator(".layout-page").count();
    expect(pageCount).toBeGreaterThan(7);
    await page.evaluate((targetPage) => {
      globalThis.__folioPlayground?.getEditorRef()?.scrollToPage(targetPage);
    }, pageCount);
    await expect(
      page
        .locator(`.layout-page[data-page-number="${pageCount}"] .layout-run`)
        .first(),
    ).toBeVisible();
    await expect
      .poll(() =>
        page
          .locator(
            `[data-folio-selection-rect][data-page-index="${pageCount - 1}"]`,
          )
          .count(),
      )
      .toBeGreaterThan(0);
    await expect(
      page.locator('[data-folio-selection-rect][data-page-index="0"]'),
    ).toHaveCount(0);
    expect(
      await page.evaluate(() =>
        globalThis.__folioPlayground?.getEditorRef()?.getSelectionText().trim(),
      ),
    ).toBe(selection.selected);
  });
});

type WrappedLine = {
  /** Client point just past the end of the wrapped line, where its last
   *  character is the space the wrap consumed. */
  caretX: number;
  caretY: number;
  /** PM range the following visual line of the same paragraph covers. */
  nextLineFrom: number;
  nextLineTo: number;
};

/** The first paragraph the layout wrapped, measured from the painted lines. */
async function firstWrappedLine(page: Page): Promise<WrappedLine> {
  const wrapped = await page.evaluate(() => {
    for (const paragraph of document.querySelectorAll(
      ".layout-page-content .layout-paragraph",
    )) {
      const lines = paragraph.querySelectorAll(".layout-line");
      if (lines.length < 2) continue;
      const [line, nextLine] = Array.from(lines);
      if (!line || !nextLine) continue;
      const pmRange = (from: Element): [number, number] | null => {
        const spans = Array.from(
          from.querySelectorAll<HTMLElement>("span[data-pm-start]"),
        );
        if (spans.length === 0) return null;
        return [
          Math.min(...spans.map((span) => Number(span.dataset["pmStart"]))),
          Math.max(...spans.map((span) => Number(span.dataset["pmEnd"]))),
        ];
      };
      const next = pmRange(nextLine);
      if (!next) continue;
      const rect = line.getBoundingClientRect();
      return {
        caretX: rect.right - 3,
        caretY: rect.top + rect.height / 2,
        nextLineFrom: next[0],
        nextLineTo: next[1],
      };
    }
    return null;
  });
  if (!wrapped) throw new Error("no wrapped paragraph was painted");
  return wrapped;
}

const selectionHead = (page: Page): Promise<number | null> =>
  page.evaluate(
    () =>
      globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView()
        ?.state.selection.head ?? null,
  );

test.describe("vertical caret navigation", () => {
  test("a click between two ArrowDowns re-resolves the visual line", async ({
    page,
  }) => {
    await mountFixture(page, "docx-editor-demo.docx");
    const wrapped = await firstWrappedLine(page);

    await page.mouse.click(wrapped.caretX, wrapped.caretY);
    await page.keyboard.press("ArrowDown");
    await expect
      .poll(() => selectionHead(page))
      .toBeGreaterThanOrEqual(wrapped.nextLineFrom);
    const stepped = await selectionHead(page);
    expect(stepped).toBeLessThanOrEqual(wrapped.nextLineTo);

    // The caret goes back with the mouse, which the editor view never sees as a
    // key: the next step must start from the line the caret is on again.
    await page.mouse.click(wrapped.caretX, wrapped.caretY);
    await expect
      .poll(() => selectionHead(page))
      .toBeLessThanOrEqual(wrapped.nextLineFrom);
    await page.keyboard.press("ArrowDown");

    await expect.poll(() => selectionHead(page)).toBe(stepped);
  });
});

/** Numbering and text of the paragraph holding the caret. */
function caretParagraph(
  page: Page,
): Promise<{ numPr: unknown; text: string } | null> {
  return page.evaluate(() => {
    const view = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    if (!view) return null;
    const paragraph = view.state.selection.$from.parent;
    return {
      numPr: paragraph.attrs["numPr"] ?? null,
      text: paragraph.textContent,
    };
  });
}

/** Put the caret at the start of a painted paragraph on the first page. */
async function caretAtParagraphStart(page: Page): Promise<void> {
  const line = page.locator(".layout-page-content .layout-line").nth(3);
  const box = await line.boundingBox();
  if (!box) throw new Error("no painted line");
  await page.mouse.click(box.x + 4, box.y + box.height / 2);
  await page.keyboard.press("Home");
}

test.describe("list autoformat", () => {
  for (const session of ["canonical"] as const) {
    for (const [marker, undo] of [
      ["- ", "Backspace"],
      ["1. ", "Backspace"],
      // The typed marker is its own undo step.
      ["- ", `${MOD}+z`],
    ] as const) {
      test(`${session}: "${marker}" typed at a paragraph start becomes a list item, and ${undo} gives back exactly what was typed`, async ({
        page,
      }) => {
        await mountFixture(page, "docx-editor-demo.docx", { session });
        await caretAtParagraphStart(page);
        const before = await caretParagraph(page);
        expect(before?.numPr).toBeNull();

        await page.keyboard.type(marker);

        // A new list: whichever instance the document defines, at level 0.
        await expect
          .poll(async () => (await caretParagraph(page))?.numPr)
          .toMatchObject({ kind: "reference", ilvl: 0 });
        expect((await caretParagraph(page))?.text).toBe(before?.text);

        await page.keyboard.press(undo);

        await expect
          .poll(async () => (await caretParagraph(page))?.numPr)
          .toBeNull();
        expect((await caretParagraph(page))?.text).toBe(
          `${marker}${before?.text ?? ""}`,
        );
      });
    }
  }
});

test.describe("a field whose result has more than one format", () => {
  const run = (text: string, bold = false): Run => ({
    type: "run",
    ...(bold ? { formatting: { bold: true } } : {}),
    content: [{ type: "text", text }],
  });
  const result = [run("20", true), run("14")];
  const fields = {
    complex: {
      type: "complexField",
      instruction: " DATE ",
      fieldType: "DATE",
      fieldCode: [
        { type: "run", content: [{ type: "instrText", text: " DATE " }] },
      ],
      fieldResult: result,
    },
    simple: {
      type: "simpleField",
      instruction: " DATE ",
      fieldType: "DATE",
      content: result,
    },
  } as const satisfies Record<string, ParagraphContent>;

  /** The marks on each field the document holds. */
  const fieldMarks = (page: Page): Promise<string[][] | undefined> =>
    page.evaluate(() => {
      const view = globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getEditorRef()
        ?.getView();
      if (!view) return undefined;
      const marks: string[][] = [];
      view.state.doc.descendants((node) => {
        if (node.type.name === "structuredField")
          marks.push(node.marks.map(({ type }) => type.name));
      });
      return marks;
    });

  for (const kind of ["complex", "simple"] as const) {
    for (const mode of ["editing", "suggesting"] as const) {
      test(`arrow keys pass a ${kind} one and typing lands beside it, ${mode}`, async ({
        page,
      }) => {
        await mountFixture(page, "sample.docx", { mode });
        const document = createEmptyDocument();
        document.package.document.content = [
          { type: "paragraph", content: [run("ab"), fields[kind], run("cd")] },
        ];
        const { bytes } = await canonicalLoadFixture(
          await createDocx(document),
        );
        await page.evaluate(async (array) => {
          const editor = globalThis.__folioPlayground?.getEditorRef();
          await editor?.loadDocumentBuffer(new Uint8Array(array));
          editor?.ensureEditorView({ focus: true });
        }, bytes);
        await expect.poll(() => docText(page)).toBe("ab2014cd");
        const sourceMarks = await fieldMarks(page);
        expect(sourceMarks).toHaveLength(1);

        const line = page.locator(".layout-page-content .layout-line").first();
        const box = await line.boundingBox();
        if (!box) throw new Error("no painted line");
        await page.mouse.click(box.x + 2, box.y + box.height / 2);
        await page.keyboard.press("Home");
        await page.keyboard.press("ArrowRight");
        await page.keyboard.press("ArrowRight");
        await page.keyboard.type("x");
        await expect.poll(() => docText(page)).toBe("abx2014cd");
        // The first step selects the field, the second passes it.
        await page.keyboard.press("ArrowRight");
        await page.keyboard.press("ArrowRight");
        await page.keyboard.type("y");
        await expect.poll(() => docText(page)).toBe("abx2014ycd");
        for (let step = 0; step < 3; step += 1)
          await page.keyboard.press("ArrowLeft");
        await page.keyboard.type("z");
        await expect.poll(() => docText(page)).toBe("abxz2014ycd");
        expect(await fieldMarks(page)).toEqual(sourceMarks);
      });
    }
  }
});

test.describe("typing + undo", () => {
  test("typing at a tracked insertion boundary stays outside the revision", async ({
    page,
  }) => {
    await mountFixture(page, "tracked-insertion-boundary.docx");

    const run = page.locator(".paged-editor__pages .docx-insertion").first();
    await expect(run).toHaveText(" promptly");
    const box = await run.boundingBox();
    if (!box) throw new Error("tracked insertion was not painted");
    const revisionId = Number(await run.getAttribute("data-revision-id"));
    expect(revisionId).toBeGreaterThan(0);

    await page.mouse.click(box.x + box.width - 0.2, box.y + box.height / 2);
    await page.keyboard.type("LOCAL");

    await expect
      .poll(() =>
        page.evaluate(() => {
          const view = globalThis.__folioPlayground
            ?.getEditorRef()
            ?.getEditorRef()
            ?.getView();
          const insertion = view?.state.schema.marks["insertion"];
          if (!view || !insertion) return null;
          const marked: string[] = [];
          view.state.doc.descendants((node) => {
            if (
              node.isText &&
              node.marks.some((mark) => mark.type === insertion)
            ) {
              marked.push(node.text ?? "");
            }
            return true;
          });
          return {
            markedText: marked.join(""),
            text: view.state.doc.textContent,
          };
        }),
      )
      .toEqual({
        markedText: " promptly",
        text: "The buyer promptlyLOCAL pays.",
      });

    const rejected = await page.evaluate(
      (id) =>
        globalThis.__folioPlayground?.getEditorRef()?.rejectAIEditOperation(id),
      revisionId,
    );
    expect(rejected).toBe(true);
    const expected = "The buyerLOCAL pays.";
    await expect.poll(() => docText(page)).toBe(expected);

    const saved = await page.evaluate(async () => {
      const buffer = await globalThis.__folioPlayground
        ?.getEditorRef()
        ?.save({ selective: false });
      return buffer ? [...new Uint8Array(buffer)] : null;
    });
    if (!saved) throw new Error("editor did not return saved DOCX bytes");
    const reopened = await parseDocx(new Uint8Array(saved), {
      detectVariables: false,
      preloadFonts: false,
    });
    expect(getDocumentText(reopened.package.document)).toBe(expected);
  });

  test("repeated trailing spaces advance the painted caret", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");

    const paragraph = page
      .locator(".layout-page-content .layout-paragraph")
      .first();
    const line = paragraph.locator(".layout-line").last();
    const visibleRun = line
      .locator(
        'span[data-pm-start][data-pm-end]:not([data-collapsed-leading-spaces="true"]):not([data-collapsed-trailing-spaces="true"])',
      )
      .last();
    const runBox = await visibleRun.boundingBox();
    if (!runBox) throw new Error("no painted text run");

    await page.mouse.click(
      runBox.x + runBox.width - 1,
      runBox.y + runBox.height / 2,
    );
    const caret = page.getByTestId("caret");
    await expect(caret).toBeVisible();
    let previousCaret = await caret.boundingBox();
    if (!previousCaret) throw new Error("no painted caret before typing");
    let previousSelection = await page.evaluate(
      () =>
        globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView()
          ?.state.selection.from ?? null,
    );
    if (previousSelection === null)
      throw new Error("no editor selection before typing");

    for (let index = 0; index < 4; index += 1) {
      await page.keyboard.press("Space");
      const expectedSelection = previousSelection + 1;
      await expect
        .poll(() =>
          page.evaluate(
            () =>
              globalThis.__folioPlayground
                ?.getEditorRef()
                ?.getEditorRef()
                ?.getView()?.state.selection.from ?? null,
          ),
        )
        .toBe(expectedSelection);

      const priorCaret = previousCaret;
      await expect
        .poll(async () => {
          const currentCaret = await caret.boundingBox();
          if (!currentCaret) return null;
          return {
            advanced: currentCaret.x - priorCaret.x > 1,
            sameRow: Math.abs(currentCaret.y - priorCaret.y) < 1,
          };
        })
        .toEqual({ advanced: true, sameRow: true });

      previousCaret = await caret.boundingBox();
      if (!previousCaret)
        throw new Error("painted caret disappeared after typing");
      previousSelection = expectedSelection;
    }

    await expect(
      line.locator(
        '[data-collapsed-trailing-spaces="true"][data-collapsed-space-advance]',
      ),
    ).toHaveCount(1);
  });

  test("a rapid burst types as a group, and one undo reverts the whole burst", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");

    // Place the caret in the first body paragraph.
    await page
      .locator(".layout-page-content .layout-paragraph")
      .first()
      .click();
    const before = await docText(page);
    expect(before).not.toContain("Qbxz");

    // Type a burst rapidly so it lands in one history group.
    await page.keyboard.type("Qbxz", { delay: 15 });
    await page.waitForTimeout(150);
    expect(await docText(page)).toContain("Qbxz");

    // One undo must revert the entire burst (grouped-undo behaviour), not a
    // single character: the document returns exactly to its pre-typing text.
    await page.keyboard.press(`${MOD}+z`);
    await page.waitForTimeout(150);
    const afterUndo = await docText(page);
    expect(afterUndo).not.toContain("Qbxz");
    expect(afterUndo).toBe(before);
  });

  test("redo after a grouped undo restores the typed burst (Shift+Z and Ctrl/Cmd+Y)", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");
    await page
      .locator(".layout-page-content .layout-paragraph")
      .first()
      .click();
    const before = await docText(page);
    expect(before).not.toContain("Qbxz");

    await page.keyboard.type("Qbxz", { delay: 15 });
    await page.waitForTimeout(150);
    expect(await docText(page)).toContain("Qbxz");

    // Grouped undo reverts the whole burst back to the pre-typing text.
    await page.keyboard.press(`${MOD}+z`);
    await page.waitForTimeout(150);
    expect(await docText(page)).toBe(before);

    // The standard redo chord (Shift held) restores the entire burst. With
    // Shift down the browser reports the uppercase "Z"; the history shortcut is
    // matched case-insensitively so this chord triggers redo.
    await page.keyboard.press(`${MOD}+Shift+z`);
    await page.waitForTimeout(150);
    expect(await docText(page)).toContain("Qbxz");

    // Undo once more, then redo via the alternate Ctrl/Cmd+Y chord also restores
    // the burst (not a stale, pre-typing snapshot).
    await page.keyboard.press(`${MOD}+z`);
    await page.waitForTimeout(150);
    expect(await docText(page)).toBe(before);

    await page.keyboard.press(`${MOD}+y`);
    await page.waitForTimeout(150);
    expect(await docText(page)).toContain("Qbxz");
  });
});

test.describe("find", () => {
  test("Cmd/Ctrl+F finds a term present in the document and reports a match count", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");
    await page
      .locator(".layout-page-content .layout-paragraph")
      .first()
      .click();

    await page.keyboard.press(`${MOD}+f`);
    const dialog = page.locator('[data-testid="find-replace-dialog"]');
    await dialog.waitFor({ state: "visible", timeout: 5000 });

    const searchInput = dialog.locator("input").first();
    await searchInput.fill("editor");

    // The dialog debounces, then renders a "<current> / <total>" counter.
    const counter = dialog.locator("text=/\\d+\\s*\\/\\s*\\d+/").first();
    await counter.waitFor({ state: "visible", timeout: 5000 });
    const counterText = (await counter.textContent()) ?? "";
    const total = Number(counterText.split("/")[1]?.trim());
    expect(total).toBeGreaterThan(0);

    // Navigating to the next match advances the current index (when >1 match).
    if (total > 1) {
      const currentBefore = Number(counterText.split("/")[0]?.trim());
      await searchInput.press("Enter");
      await page.waitForTimeout(200);
      const currentAfter = Number(
        ((await counter.textContent()) ?? "").split("/")[0]?.trim(),
      );
      expect(currentAfter).not.toBe(currentBefore);
    }
  });

  // The shipped FindReplaceDialog renders find-only: a search field, match-case
  // / whole-word toggles, and prev/next navigation. `onReplace` / `onReplaceAll`
  // are wired at the props level (DocxEditorDialogs) but no replace input or
  // "Replace all" control is rendered, so a replace cannot be driven through the
  // product without UI changes. Reported, not hacked around.
  test.skip("find/replace: replace via the dialog", () => {});
});

test.describe("table", () => {
  test("inserting and deleting rows and columns changes the table structure", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");

    const rows0 = await countNodes(page, "tableRow");
    const cols0 = await firstRowCellCount(page);
    expect(rows0).toBeGreaterThan(0);
    expect(cols0).toBeGreaterThan(0);

    // Insert a row below -> row count grows.
    await (
      await openTableCellMenu(page)
    )
      .getByRole("menuitem", { name: "Insert row below" })
      .click();
    await page.waitForTimeout(250);
    const rowsAfterInsert = await countNodes(page, "tableRow");
    expect(rowsAfterInsert).toBeGreaterThan(rows0);

    // Insert a column right -> the first row gains exactly one cell (a collapsed
    // caret must add a single column, uniformly, not one per existing column).
    await (
      await openTableCellMenu(page)
    )
      .getByRole("menuitem", { name: "Insert column right" })
      .click();
    await page.waitForTimeout(250);
    const colsAfterInsert = await firstRowCellCount(page);
    expect(colsAfterInsert).toBe(cols0 + 1);

    // Delete a row -> row count shrinks again.
    await (
      await openTableCellMenu(page)
    )
      .getByRole("menuitem", { name: "Delete row" })
      .click();
    await page.waitForTimeout(250);
    expect(await countNodes(page, "tableRow")).toBeLessThan(rowsAfterInsert);

    // Delete a column -> the first row loses a cell again.
    await (
      await openTableCellMenu(page)
    )
      .getByRole("menuitem", { name: "Delete column" })
      .click();
    await page.waitForTimeout(250);
    expect(await firstRowCellCount(page)).toBeLessThan(colsAfterInsert);
  });
});

test.describe("insert toolbar", () => {
  test("the opt-in Insert Table control adds a table to the document model", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");

    // Place the caret in a body paragraph (outside any existing table) so the
    // insert lands in the flow, then count the table nodes before inserting.
    await page
      .locator(".layout-page-content .layout-paragraph")
      .first()
      .click();
    const tablesBefore = await countNodes(page, "table");

    // The Insert group renders only because the playground passes the opt-in
    // `onInsert*` handlers; clicking it runs the real `insertTableInView` op.
    const insertTable = page.locator('[data-testid="toolbar-insert-table"]');
    await revealTool(page, insertTable);
    await insertTable.click();
    await page.waitForTimeout(250);

    // A new table node appears in the live ProseMirror document.
    expect(await countNodes(page, "table")).toBe(tablesBefore + 1);
  });

  test("activating an insert control by keyboard refocuses the editor for typing", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");
    await page
      .locator(".layout-page-content .layout-paragraph")
      .first()
      .click();

    // Move focus to the button and activate it with the keyboard (not a click):
    // mouse clicks refocus via the bar's mouse-up handler, but keyboard
    // activation must refocus the editor itself, or typing is swallowed by the
    // still-focused toolbar button.
    const insertTable = page.locator('[data-testid="toolbar-insert-table"]');
    await revealTool(page, insertTable);
    await insertTable.focus();
    await page.keyboard.press("Enter");
    await page.waitForTimeout(250);

    // The caret is back in the document, so typed text lands in the model
    // rather than being dropped on the focused button.
    await page.keyboard.type("Zqx", { delay: 15 });
    await page.waitForTimeout(150);
    expect(await docText(page)).toContain("Zqx");
  });
});

test.describe("header/footer", () => {
  // Reads the header's hidden content editor (the `[data-hf-r-id]` ProseMirror
  // that backs the painted `.layout-page-header`).
  const headerContent = (page: Page) =>
    page.evaluate(
      () =>
        document.querySelector("[data-hf-r-id] .ProseMirror")?.textContent ??
        "",
    );

  // Text of every header in the *saved* document model. `getDocument()`
  // (buildCurrentDocument) flushes the persistent hidden header/footer views
  // into the returned Document, so this is exactly what a "Save As .docx" would
  // serialise — the round-trip persistence path, independent of any UI commit.
  const savedHeaderText = (page: Page) =>
    page.evaluate(() => {
      const doc = globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getDocument() as {
        package?: { headers?: unknown };
      } | null;
      const collect = (node: unknown): string => {
        if (typeof node === "string") return node;
        if (node === null || typeof node !== "object") return "";
        const record = node as Record<string, unknown>;
        if (typeof record["text"] === "string") return record["text"];
        const content = record["content"];
        if (Array.isArray(content)) return content.map(collect).join("");
        return collect(content);
      };
      const headers = doc?.package?.headers;
      const values =
        headers instanceof Map
          ? [...headers.values()]
          : Object.values(headers ?? {});
      return values.map((value) => collect(value)).join("");
    });

  test("double-clicking the header enters edit mode and edits land in the header", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");

    const header = page.locator(".layout-page-header").first();
    await header.scrollIntoViewIfNeeded();
    expect(await headerContent(page)).not.toContain("HdrMark");

    // Double-click enters header edit mode (routed via the headless
    // useHeaderFooterEditor double-click handler) and places the caret in the
    // header content editor.
    await header.dblclick();
    await page
      .locator(".hf-inline-editor")
      .waitFor({ state: "visible", timeout: 5000 });

    await page.keyboard.type("HdrMark", { delay: 15 });
    await page.waitForTimeout(150);

    // The typed text lands in the live header content editor.
    expect(await headerContent(page)).toContain("HdrMark");

    // Round-trip persistence: the edit is already in the saved document model
    // (getDocument flushes the persistent header/footer views), so a save would
    // write it into the .docx without depending on any UI commit step.
    expect(await savedHeaderText(page)).toContain("HdrMark");
  });

  test("double-clicking an image-only header still routes edits into the header", async ({
    page,
  }) => {
    await mountFixture(page, "podily-bps.docx");

    const header = page.locator(".layout-page-header").first();
    await header.scrollIntoViewIfNeeded();

    // This first-page header holds only a floating logo image plus an empty
    // paragraph — there is no body-flow text under the cursor. A double-click in
    // the header band must still enter header edit mode AND land the caret in the
    // header content editor, rather than falling through to the body (the nearest
    // editable text). Regression guard for the title-page / image-only header.
    await header.dblclick();
    await page
      .locator(".hf-inline-editor")
      .waitFor({ state: "visible", timeout: 5000 });

    // Pause before typing: a real user does not type instantly, so focus must
    // stay in the header view past the brief entry-focus window, not snap back
    // to the body once the window elapses.
    await page.waitForTimeout(1200);
    await page.keyboard.type("HdrMark", { delay: 15 });
    await page.waitForTimeout(150);

    const result = await page.evaluate(() => {
      const top = (
        globalThis as unknown as {
          __folioPlayground: {
            getEditorRef: () => {
              getDocument?: () => { package?: { headers?: unknown } };
              getEditorRef: () => {
                getView?: () => {
                  state: { doc: { textContent: string } };
                } | null;
              };
            };
          };
        }
      ).__folioPlayground.getEditorRef();
      const headers = top.getDocument?.()?.package?.headers;
      const modelJson = JSON.stringify(
        headers instanceof Map ? [...headers.values()] : (headers ?? {}),
      );
      return {
        painted:
          document.querySelector('[data-page-number="1"] .layout-page-header')
            ?.textContent ?? "",
        modelHasEdit: modelJson.includes("HdrMark"),
        body: top.getEditorRef().getView?.()?.state.doc.textContent ?? "",
      };
    });

    // The edit is visible in the painted header (the user sees what they type)...
    expect(result.painted).toContain("HdrMark");
    // ...is persisted into the saved document model (survives save)...
    expect(result.modelHasEdit).toBe(true);
    // ...and never leaks into the body (the nearest editable text).
    expect(result.body).not.toContain("HdrMark");
  });

  // NOTE: the *UI* save-on-body-click / save-on-exit commit path is not driven
  // here. While the inline header overlay is open the painted body paragraph is
  // not hittable, so a synthetic body click times out (a Playwright limitation,
  // not a product bug). Persistence itself is asserted above via getDocument():
  // the persistent hidden HF view holds the edit and is flushed on save, so the
  // edit is never dropped.
});

test.describe("image", () => {
  // No fixture exposes a body-level image: sample / docx-editor-demo ship none,
  // and podily-bps's only image is a header logo (word/media in header rels),
  // not selectable from the body. Driving a resize would require inserting an
  // image (file upload) and dragging the overlay's resize handles, which carry
  // no stable selector. Skipped and reported rather than instrumenting the
  // product or hand-authoring a binary fixture.
  test.skip("resizing a selected image updates its dimensions", () => {});
});

test.describe("rendered page-break hints", () => {
  for (const session of ["canonical"] as const) {
    test(`cached hints remain advisory without duplicating structural breaks (${session} session)`, async ({
      page,
    }) => {
      await mountFixture(page, "sample.docx", { session });

      // A host replaces the document through the public loading API, so the
      // editing engine sees the hints as any opened package carries them.
      const replaceDocument = async (
        mode:
          | "hintAfterContent"
          | "hintAfterBreak"
          | "explicitAndHintAfterContent"
          | "explicitAndHintAfterBreak",
      ) => {
        const document = createEmptyDocument({ initialText: "First page" });
        const textParagraph = (text: string) => ({
          type: "paragraph" as const,
          content: [
            {
              type: "run" as const,
              content: [{ type: "text" as const, text }],
            },
          ],
        });
        const hinted = {
          ...textParagraph("Hinted paragraph"),
          renderedPageBreakBefore: true,
          ...(mode.startsWith("explicit")
            ? { formatting: { pageBreakBefore: true } }
            : {}),
        };
        const pageBreak = {
          type: "paragraph" as const,
          content: [
            {
              type: "run" as const,
              content: [{ type: "break" as const, breakType: "page" as const }],
            },
          ],
        };
        document.package.document.content.push(
          ...(mode.endsWith("AfterContent") ? [hinted] : [pageBreak, hinted]),
        );
        const { bytes } = await canonicalLoadFixture(
          await createDocx(document),
        );
        await page.evaluate(async (array) => {
          await globalThis.__folioPlayground
            ?.getEditorRef()
            ?.loadDocumentBuffer(new Uint8Array(array));
        }, bytes);
      };

      const waitForPages = async (count: number) => {
        await page.waitForFunction(
          (expected) =>
            document.querySelectorAll(".layout-page").length === expected,
          count,
        );
      };

      await replaceDocument("hintAfterContent");
      await waitForPages(1);

      await replaceDocument("hintAfterBreak");
      await waitForPages(2);

      await replaceDocument("explicitAndHintAfterContent");
      await waitForPages(2);

      await replaceDocument("hintAfterContent");
      await waitForPages(1);

      // The page break already opened a page, so w:pageBreakBefore starts there.
      await replaceDocument("explicitAndHintAfterBreak");
      await waitForPages(2);
      await expect(
        page
          .locator(".layout-page")
          .nth(1)
          .locator(".layout-page-content .layout-line", {
            hasText: "Hinted paragraph",
          }),
      ).toHaveCount(1);
    });
  }
});

test.describe("document loading", () => {
  test("loading a new document into a live editor view replaces the painted content", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");
    const marker = "LOADED-DOCUMENT-MARKER";
    expect(await docText(page)).not.toContain(marker);

    // Same metadata as the mounted document (a clone), only the first text
    // run differs: the load must register as external because it IS a load,
    // not because the document's signature happens to change.
    await page.evaluate((text) => {
      const editor = globalThis.__folioPlayground?.getEditorRef();
      const current = editor?.getDocument();
      if (!editor || !current) throw new Error("no loaded document");
      const next = structuredClone(current);
      const replaceFirstText = (node: unknown): boolean => {
        if (Array.isArray(node)) return node.some(replaceFirstText);
        if (node === null || typeof node !== "object") return false;
        const record = node as Record<string, unknown>;
        if (record["type"] === "text" && typeof record["text"] === "string") {
          record["text"] = text;
          return true;
        }
        return Object.values(record).some(replaceFirstText);
      };
      if (!replaceFirstText(next.package.document.content)) {
        throw new Error("fixture has no text run to replace");
      }
      editor.loadDocument(next);
    }, marker);

    await expect
      .poll(() => docText(page), { timeout: 10_000 })
      .toContain(marker);
    await expect(page.locator(".layout-page").first()).toContainText(marker);
  });
});

test.describe("zoom", () => {
  test("setZoom updates getZoom and scales the rendered page", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");

    const pageWidth = async () =>
      (await page.locator(".layout-page").first().boundingBox())?.width ?? 0;

    expect(
      await page.evaluate(() =>
        globalThis.__folioPlayground?.getEditorRef()?.getZoom(),
      ),
    ).toBe(1);
    const width1 = await pageWidth();

    await page.evaluate(() =>
      globalThis.__folioPlayground?.getEditorRef()?.setZoom(1.5),
    );
    await page.waitForTimeout(250);

    expect(
      await page.evaluate(() =>
        globalThis.__folioPlayground?.getEditorRef()?.getZoom(),
      ),
    ).toBe(1.5);
    const ratio = (await pageWidth()) / width1;
    expect(ratio).toBeGreaterThan(1.3);
    expect(ratio).toBeLessThan(1.7);
  });

  test("the in-toolbar zoom control changes the editor zoom", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");

    expect(
      await page.evaluate(() =>
        globalThis.__folioPlayground?.getEditorRef()?.getZoom(),
      ),
    ).toBe(1);

    // The toolbar zoom widget (a labelled "Zoom" group holding a Select) is the
    // canonical zoom UI. Open it and pick 150%; the editor zoom must follow.
    const zoomGroup = page.getByRole("group", { name: "Zoom" });
    await revealTool(page, zoomGroup);
    await zoomGroup.getByRole("combobox").click();
    await page.getByRole("option", { name: "150%" }).click();
    await page.waitForTimeout(200);

    expect(
      await page.evaluate(() =>
        globalThis.__folioPlayground?.getEditorRef()?.getZoom(),
      ),
    ).toBe(1.5);
  });

  test("Ctrl/Cmd+wheel pinch zooms in smoothly without slamming to the max", async ({
    page,
  }) => {
    await mountFixture(page, "sample.docx");
    expect(
      await page.evaluate(() =>
        globalThis.__folioPlayground?.getEditorRef()?.getZoom(),
      ),
    ).toBe(1);

    // Simulate a trackpad pinch-in: a burst of small-deltaY ctrlKey wheel events
    // over the scroll container. The continuous factor must nudge zoom up gently
    // (proving the listener attached past the container's late mount), not jump
    // it toward the max the way a discrete per-event step would.
    await page.evaluate(() => {
      const el = document.querySelector("[data-folio-scroll]");
      for (let i = 0; i < 20; i += 1) {
        el?.dispatchEvent(
          new WheelEvent("wheel", {
            deltaY: -4,
            ctrlKey: true,
            bubbles: true,
            cancelable: true,
          }),
        );
      }
    });
    await page.waitForTimeout(200);

    const zoom = await page.evaluate(() =>
      globalThis.__folioPlayground?.getEditorRef()?.getZoom(),
    );
    expect(zoom).toBeGreaterThan(1);
    expect(zoom).toBeLessThan(1.6);
  });
});
