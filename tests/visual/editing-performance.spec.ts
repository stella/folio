import { expect, test } from "@playwright/test";
import type { Page } from "@playwright/test";

import { TRANSACTION_LAYOUT_TIMING } from "../../packages/core/src/controller/layoutScheduler";
import type {
  HiddenEditorPhase,
  HiddenEditorStateReason,
  LayoutPhase,
  LayoutRunReason,
} from "../../packages/core/src/layout-engine/layoutInstrumentation";
import { PAINTED_START_SELECTOR } from "../../packages/core/src/utils/paintedPositions";
import { PLAYGROUND_ERROR_STATUS_SELECTOR } from "../../packages/playground/src/playgroundStatus";
import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";
import { driveBrowserIme } from "./browserImeDriver";

const PARAGRAPH_COUNT = 1500;
const TYPING_TEXT = "abc";
const TARGET_VIRTUAL_PAGE_INDEX = 20;
const TARGET_VIRTUAL_PAGE_NUMBER = TARGET_VIRTUAL_PAGE_INDEX + 1;
const MIN_LARGE_DOC_PAGES = TARGET_VIRTUAL_PAGE_NUMBER;
const MIN_DEMO_DOC_PAGES = 3;

const INITIAL_LOAD_MEASURE_BLOCK_BUDGET = PARAGRAPH_COUNT + 10;
const DEMO_INITIAL_MEASURE_BLOCK_BUDGET = 60;
const INITIAL_RENDERED_PAGE_BUDGET = 4;
// On a paused clock a typed burst coalesces into one layout pass that
// remeasures only the edited block.
const BURST_LAYOUT_COMPLETIONS = 1;
const BURST_MEASURED_BLOCKS = 1;

// Playwright's fake clock runs requestAnimationFrame callbacks every 16 ms.
const FAKE_CLOCK_FRAME_MS = 16;
// A burst's last pass starts within the scheduler's latency cap and runs after
// two frames: one to present the committed line, one for the pass.
const BURST_SETTLE_MS =
  TRANSACTION_LAYOUT_TIMING.maxDelayMs + 2 * FAKE_CLOCK_FRAME_MS;
// Covers the round trip between reading the page's time and pausing at it.
const CLOCK_PAUSE_LEAD_MS = 5_000;

type LayoutWorkStats = {
  hiddenEditorPhases: Record<HiddenEditorPhase, number>;
  hiddenStateCreations: Record<HiddenEditorStateReason, number>;
  layoutCompletions: number;
  layoutErrors: { message: string; reason: LayoutRunReason }[];
  layoutPhases: Record<LayoutPhase, number>;
  layoutReasons: Record<LayoutRunReason, number>;
  measureBlockCalls: number;
  measureBlockErrors: {
    blockIndex: number;
    blockKind: string;
    message: string;
  }[];
  reuseMeasureCalls: number;
};

type LayoutSnapshot = {
  pages: {
    fragments: {
      fromLine?: number | undefined;
      fromRow?: number | undefined;
      height?: number | undefined;
      kind: string;
      pmEnd?: number | undefined;
      pmStart?: number | undefined;
      toLine?: number | undefined;
      toRow?: number | undefined;
      width?: number | undefined;
      x: number;
      y: number;
    }[];
    number: number;
  }[];
};

declare global {
  var __folioPlayground:
    | {
        getEditorRef: () => DocxEditorRef | null;
      }
    | undefined;
  var __folioEditingGateStats: LayoutWorkStats | undefined;
  var __resetFolioEditingGateStats: (() => void) | undefined;
  var __folioLayoutChangeWatcher:
    | {
        count: number;
        unsubscribe: () => void;
      }
    | undefined;
}

test("typing in a large document does not remeasure every block during the burst", async ({
  page,
}) => {
  await installLayoutMeasurement(page);
  await page.clock.install();

  await page.goto(`/?paragraphs=${PARAGRAPH_COUNT}`);
  await waitForLargeDocumentReady(page);

  await expect(
    page.locator(".paged-editor__hidden-pm .ProseMirror"),
  ).toHaveCount(1);

  const initialStats = await readLayoutMeasurementStats(page);
  console.info("folio initial layout diagnostic", {
    hiddenEditorPhases: initialStats.hiddenEditorPhases,
    hiddenStateCreations: initialStats.hiddenStateCreations,
    initialLayoutCompletions: initialStats.layoutCompletions,
    initialMeasureBlockCalls: initialStats.measureBlockCalls,
    initialReasons: initialStats.layoutReasons,
    paragraphCount: PARAGRAPH_COUNT,
  });
  expect(initialStats.layoutErrors).toEqual([]);
  expect(initialStats.measureBlockErrors).toEqual([]);
  expect(initialStats.layoutReasons.initial).toBe(1);
  expect(initialStats.layoutCompletions).toBe(1);
  expect(initialStats.measureBlockCalls).toBeGreaterThanOrEqual(
    PARAGRAPH_COUNT,
  );
  expect(initialStats.measureBlockCalls).toBeLessThanOrEqual(
    INITIAL_LOAD_MEASURE_BLOCK_BUDGET,
  );
  expect(totalHiddenStateCreations(initialStats)).toBe(0);
  expect(initialStats.hiddenEditorPhases["editor-view"]).toBe(1);

  const docTextLengthBefore = await readLiveDocTextLength(page);
  const downstreamPmStartBefore = await readFirstPmStartOnRenderedPage(page, 1);

  await clickFirstParagraph(page);
  await typeBurstOnPausedClock(page, TYPING_TEXT, docTextLengthBefore);
  await waitForTypedEditSettled({
    browserPage: page,
    expectedDocTextLength: docTextLengthBefore + TYPING_TEXT.length,
    expectedDownstreamPmStart: downstreamPmStartBefore + TYPING_TEXT.length,
  });

  const hiddenHost = await readHiddenEditorHostInfo(page);
  expect(hiddenHost.wrapperClass).toContain("paged-editor__hidden-pm-wrapper");
  expect(hiddenHost.wrapperHeight).toBe("1px");
  expect(hiddenHost.wrapperOverflow).toBe("hidden");
  expect(hiddenHost.wrapperWidth).toBe("1px");
  expect(hiddenHost.wrapperContain).toContain("layout");
  expect(hiddenHost.wrapperContain).toContain("paint");
  expect(hiddenHost.hostPosition).toBe("absolute");
  expect(hiddenHost.hostAriaHidden).toBeNull();
  expect(hiddenHost.pmRootAriaHidden).toBeNull();
  expect(hiddenHost.pmRootAriaReadonly).toBe("false");
  expect(hiddenHost.pmRootAutocapitalize).toBe("off");
  expect(hiddenHost.pmRootAutocorrect).toBe("off");
  expect(hiddenHost.pmRootRole).toBe("textbox");
  expect(hiddenHost.pmRootSpellcheck).toBe("false");
  expect(hiddenHost.pmRootTranslate).toBe("no");

  const stats = await readLayoutMeasurementStats(page);
  const downstreamPmStartAfter = await readFirstPmStartOnRenderedPage(page, 1);

  console.info("folio typing burst layout diagnostic", {
    downstreamPmShift: downstreamPmStartAfter - downstreamPmStartBefore,
    hiddenStateCreations: initialStats.hiddenStateCreations,
    initialMeasureBlockCalls: initialStats.measureBlockCalls,
    initialReasons: initialStats.layoutReasons,
    layoutCompletions: stats.layoutCompletions,
    layoutReasons: stats.layoutReasons,
    measureBlockCalls: stats.measureBlockCalls,
    paragraphCount: PARAGRAPH_COUNT,
    typedCharacters: TYPING_TEXT.length,
  });

  expect(stats.layoutErrors).toEqual([]);
  expect(stats.measureBlockErrors).toEqual([]);
  expect(stats.layoutCompletions).toBe(BURST_LAYOUT_COMPLETIONS);
  expect(stats.layoutReasons.initial).toBe(0);
  expect(stats.layoutReasons.transaction).toBeGreaterThan(0);
  expect(stats.measureBlockCalls).toBe(BURST_MEASURED_BLOCKS);
  expect(downstreamPmStartAfter).toBe(
    downstreamPmStartBefore + TYPING_TEXT.length,
  );
});

test("fixture initial load does not perform duplicate font-ready relayout", async ({
  page,
}) => {
  await installLayoutMeasurement(page);

  await page.goto("/?file=docx-editor-demo.docx");
  await waitForFixtureDocumentReady(page, MIN_DEMO_DOC_PAGES);

  const stats = await readLayoutMeasurementStats(page);
  console.info("folio fixture initial layout diagnostic", {
    layoutCompletions: stats.layoutCompletions,
    layoutReasons: stats.layoutReasons,
    measureBlockCalls: stats.measureBlockCalls,
  });

  expect(stats.layoutErrors).toEqual([]);
  expect(stats.measureBlockErrors).toEqual([]);
  expect(stats.layoutReasons.initial).toBe(1);
  expect(stats.layoutCompletions).toBe(1);
  expect(stats.layoutReasons["font-ready"]).toBe(0);
  expect(stats.measureBlockCalls).toBeGreaterThan(0);
  expect(stats.measureBlockCalls).toBeLessThanOrEqual(
    DEMO_INITIAL_MEASURE_BLOCK_BUDGET,
  );
});

test("incremental layout after editing stays stable and matches a fresh full relayout", async ({
  page,
}) => {
  await installLayoutMeasurement(page);
  await page.clock.install();

  await page.goto(`/?paragraphs=${PARAGRAPH_COUNT}`);
  await waitForLargeDocumentReady(page);

  const beforeEditSnapshot = await readLayoutSnapshot(page);
  const docTextLengthBefore = await readLiveDocTextLength(page);
  const downstreamPmStartBefore = await readFirstPmStartOnRenderedPage(page, 1);

  await clickFirstParagraph(page);
  const beforeTyping = await readEditState(page);
  expect(beforeTyping.anchor).toBe(beforeTyping.head);
  await typeBurstOnPausedClock(page, TYPING_TEXT, docTextLengthBefore);
  await waitForTypedEditSettled({
    browserPage: page,
    expectedDocTextLength: docTextLengthBefore + TYPING_TEXT.length,
    expectedDownstreamPmStart: downstreamPmStartBefore + TYPING_TEXT.length,
  });

  const idleStats = await readLayoutMeasurementStats(page);
  expect(idleStats.layoutErrors).toEqual([]);
  expect(idleStats.measureBlockErrors).toEqual([]);
  expect(idleStats.layoutCompletions).toBe(BURST_LAYOUT_COMPLETIONS);
  expect(idleStats.layoutReasons.initial).toBe(0);
  expect(idleStats.layoutReasons.transaction).toBeGreaterThan(0);
  expect(idleStats.measureBlockCalls).toBe(BURST_MEASURED_BLOCKS);

  const afterTyping = await readEditState(page);
  expect(afterTyping.anchor).toBe(beforeTyping.anchor + TYPING_TEXT.length);
  expect(afterTyping.head).toBe(afterTyping.anchor);
  expect(afterTyping.text).toBe(
    beforeTyping.text.slice(0, beforeTyping.offset) +
      TYPING_TEXT +
      beforeTyping.text.slice(beforeTyping.offset),
  );

  const idleSnapshot = await readLayoutSnapshot(page);
  expect(idleSnapshot.pages.length).toBeGreaterThanOrEqual(MIN_LARGE_DOC_PAGES);
  expect(idleSnapshot).not.toEqual(beforeEditSnapshot);

  await resetLayoutMeasurementStats(page);
  await page.evaluate(() => {
    const pagedEditor = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef();
    if (!pagedEditor) {
      throw new Error("Expected a mounted PagedEditor before relayout");
    }
    pagedEditor.relayout();
  });
  await page.waitForFunction(
    () => (globalThis.__folioEditingGateStats?.layoutCompletions ?? 0) >= 1,
  );
  await flushAnimationFrames(page);

  const relayoutStats = await readLayoutMeasurementStats(page);
  expect(relayoutStats.layoutErrors).toEqual([]);
  expect(relayoutStats.measureBlockErrors).toEqual([]);
  expect(relayoutStats.layoutCompletions).toBe(1);
  expect(relayoutStats.layoutReasons.manual).toBe(1);
  expect(
    relayoutStats.measureBlockCalls + relayoutStats.reuseMeasureCalls,
  ).toBeGreaterThanOrEqual(PARAGRAPH_COUNT);

  const fullRelayoutSnapshot = await readLayoutSnapshot(page);
  expect(idleSnapshot).toEqual(fullRelayoutSnapshot);

  // Replaying history must restore the same document positions and geometry,
  // even for pages outside the rendered window.
  for (const [shortcut, state, layout, downstream] of [
    [
      "ControlOrMeta+z",
      beforeTyping,
      beforeEditSnapshot,
      downstreamPmStartBefore,
    ],
    [
      "ControlOrMeta+Shift+z",
      afterTyping,
      idleSnapshot,
      downstreamPmStartBefore + TYPING_TEXT.length,
    ],
  ] as const) {
    await resetLayoutMeasurementStats(page);
    await page.keyboard.press(shortcut);
    await waitForTypedEditSettled({
      browserPage: page,
      expectedDocTextLength: state.text.length,
      expectedDownstreamPmStart: downstream,
    });
    expect(await readEditState(page)).toEqual(state);
    expect(await readLayoutSnapshot(page)).toEqual(layout);
    const historyStats = await readLayoutMeasurementStats(page);
    expect(historyStats.layoutErrors).toEqual([]);
    expect(historyStats.measureBlockErrors).toEqual([]);
  }
});

test("virtualized long documents render later pages on scroll", async ({
  page,
}) => {
  await installLayoutMeasurement(page);

  await page.goto(`/?paragraphs=${PARAGRAPH_COUNT}`);
  await waitForLargeDocumentReady(page);

  const initialRenderedPages = await page
    .locator(".layout-page-content")
    .count();
  expect(initialRenderedPages).toBeGreaterThan(0);
  expect(initialRenderedPages).toBeLessThanOrEqual(
    INITIAL_RENDERED_PAGE_BUDGET,
  );

  const targetPage = page.locator(
    `.layout-page[data-page-index="${TARGET_VIRTUAL_PAGE_INDEX}"]`,
  );
  await expect(targetPage.locator(".layout-page-content")).toHaveCount(0);

  const firstFrame = await targetPage.evaluate(async (shell) => {
    const root = globalThis.__folioPlayground?.getEditorRef()?.getScrollRoot();
    if (!root) {
      throw new Error("Missing editor scroll root");
    }
    const before = root.scrollTop;
    const scrolled = new Promise<void>((resolve) => {
      root.addEventListener("scroll", () => resolve(), { once: true });
    });
    shell.scrollIntoView({ block: "center", behavior: "instant" });
    if (root.scrollTop === before) {
      throw new Error("Expected a jump to an unpainted page");
    }
    await scrolled;
    // Inspect the destination during scroll delivery, before the intersection
    // observer can populate a blank shell on a later frame.
    const viewport = root.getBoundingClientRect();
    const runs = shell.querySelectorAll(
      ".layout-page-content .layout-run-text",
    );
    return Array.from(runs).some((run) => {
      const rect = run.getBoundingClientRect();
      return (
        rect.width > 0 &&
        rect.bottom > viewport.top &&
        rect.top < viewport.bottom &&
        !!run.textContent?.trim()
      );
    });
  });
  expect(firstFrame).toBe(true);
  await expect(targetPage.locator(".layout-page-content")).toHaveCount(1);

  const stats = await readLayoutMeasurementStats(page);
  expect(stats.layoutErrors).toEqual([]);
  expect(stats.measureBlockErrors).toEqual([]);
});

test("a distant page accepts composition and copies the full edit across virtual pages", async ({
  page,
}) => {
  await installLayoutMeasurement(page);
  await page.goto(`/?paragraphs=${PARAGRAPH_COUNT}`);
  await waitForLargeDocumentReady(page);

  const target = page.locator(
    `.layout-page[data-page-index="${TARGET_VIRTUAL_PAGE_INDEX}"]`,
  );
  const content = target.locator(".layout-page-content");
  await expect(content).toHaveCount(0);
  await target.scrollIntoViewIfNeeded();
  await content.locator(".layout-run-text").nth(2).click();
  const start = await readFirstPmStartOnRenderedPage(
    page,
    TARGET_VIRTUAL_PAGE_INDEX,
  );
  await expect
    .poll(async () => (await readEditState(page)).head)
    .toBeGreaterThanOrEqual(start);
  const before = await readEditState(page);
  expect(before.anchor).toBe(before.head);

  const committed = "契約";
  await driveBrowserIme(page, {
    kind: "imeReplacement",
    updates: ["契", committed],
    completion: "commit",
  });
  const expected =
    before.text.slice(0, before.offset) +
    committed +
    before.text.slice(before.offset);
  await expect
    .poll(async () => (await readEditState(page)).text)
    .toBe(expected);
  await expect(content).toContainText(committed);

  await page.keyboard.press("ControlOrMeta+a");
  const copy = await page.evaluate(() => {
    const view = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    if (!view || document.activeElement !== view.dom) {
      throw new TypeError("Expected the native editor to retain focus");
    }
    const clipboardData = new DataTransfer();
    const event = new ClipboardEvent("copy", {
      bubbles: true,
      cancelable: true,
      clipboardData,
    });
    view.dom.dispatchEvent(event);
    const { doc } = view.state;
    return {
      handled: event.defaultPrevented,
      text: clipboardData.getData("text/plain"),
      expected: doc.textBetween(0, doc.content.size, "\n\n"),
    };
  });
  expect(copy.handled).toBe(true);
  expect(copy.text).toContain(committed);
  expect(copy.text).toBe(copy.expected);

  await page.keyboard.press("ControlOrMeta+z");
  await expect
    .poll(async () => (await readEditState(page)).text)
    .toBe(before.text);
  await target.scrollIntoViewIfNeeded();
  await expect(content).toHaveCount(1);
  await expect(content).not.toContainText(committed);
  const stats = await readLayoutMeasurementStats(page);
  expect(stats.layoutErrors).toEqual([]);
  expect(stats.measureBlockErrors).toEqual([]);
});

test("block geometry becomes available when a virtual page is painted", async ({
  page,
}) => {
  await installLayoutMeasurement(page);

  await page.goto(`/?paragraphs=${PARAGRAPH_COUNT}`);
  await waitForLargeDocumentReady(page);

  const target = await page.evaluate((targetPageNumber) => {
    const ref = globalThis.__folioPlayground?.getEditorRef();
    const snapshot = ref?.createAIEditSnapshot();
    const block = snapshot?.blocks.find(({ id }) =>
      ref
        ? ref.getTargetPage(
            { type: "block", story: "main", blockId: id },
            snapshot,
          ) === targetPageNumber
        : false,
    );
    return block
      ? { blockId: block.id, rect: ref?.getBlockRect(block.id) ?? null }
      : null;
  }, TARGET_VIRTUAL_PAGE_NUMBER);
  expect(target).not.toBeNull();
  expect(target?.rect).toBeNull();

  const targetPage = page.locator(
    `.layout-page[data-page-index="${TARGET_VIRTUAL_PAGE_INDEX}"]`,
  );
  await expect(targetPage.locator(".layout-page-content")).toHaveCount(0);

  await page.evaluate(() => {
    const ref = globalThis.__folioPlayground?.getEditorRef();
    if (!ref) {
      throw new Error("Expected a mounted DocxEditorRef before scroll");
    }
    const watcher = {
      count: 0,
      unsubscribe: (): void => undefined,
    };
    watcher.unsubscribe = ref.onLayoutChange(() => {
      watcher.count += 1;
    });
    globalThis.__folioLayoutChangeWatcher = watcher;
  });

  await targetPage.scrollIntoViewIfNeeded();
  await expect(targetPage.locator(".layout-page-content")).toHaveCount(1);

  const layoutChangeCount = await page.evaluate(() => {
    const watcher = globalThis.__folioLayoutChangeWatcher;
    watcher?.unsubscribe();
    globalThis.__folioLayoutChangeWatcher = undefined;
    return watcher?.count ?? 0;
  });
  expect(layoutChangeCount).toBeGreaterThan(0);

  const paintedRect = await page.evaluate((blockId) => {
    return (
      globalThis.__folioPlayground?.getEditorRef()?.getBlockRect(blockId) ??
      null
    );
  }, target?.blockId ?? "");
  expect(paintedRect?.blockId).toBe(target?.blockId);
  expect(paintedRect?.page).toBe(TARGET_VIRTUAL_PAGE_NUMBER);
  expect(paintedRect?.top).toBeGreaterThan(0);
  expect(paintedRect?.width).toBeGreaterThan(0);
  expect(paintedRect?.height).toBeGreaterThan(0);

  const stats = await readLayoutMeasurementStats(page);
  expect(stats.layoutErrors).toEqual([]);
  expect(stats.measureBlockErrors).toEqual([]);
});

async function installLayoutMeasurement(browserPage: Page): Promise<void> {
  await browserPage.addInitScript(() => {
    const makeLayoutPhaseCounters = (): Record<LayoutPhase, number> => ({
      "flow-blocks": 0,
      "header-footer": 0,
      "initial-fonts": 0,
      "layout-document": 0,
      "measure-blocks": 0,
      "render-pages": 0,
    });
    const makeHiddenEditorPhaseCounters = (): Record<
      HiddenEditorPhase,
      number
    > => ({
      "editor-state": 0,
      "editor-view": 0,
      "to-prose-doc": 0,
      "update-state": 0,
    });

    const makeStats = (): LayoutWorkStats => ({
      hiddenEditorPhases: makeHiddenEditorPhaseCounters(),
      hiddenStateCreations: { "external-document": 0, mount: 0 },
      layoutCompletions: 0,
      layoutErrors: [],
      layoutPhases: makeLayoutPhaseCounters(),
      layoutReasons: {
        "font-ready": 0,
        "hyphenation-ready": 0,
        initial: 0,
        "layout-input": 0,
        manual: 0,
        transaction: 0,
      },
      measureBlockCalls: 0,
      measureBlockErrors: [],
      reuseMeasureCalls: 0,
    });

    globalThis.__folioEditingGateStats = makeStats();
    globalThis.__resetFolioEditingGateStats = () => {
      globalThis.__folioEditingGateStats = makeStats();
    };
    globalThis.__folioLayoutInstrumentation = {
      onHiddenEditorPhase(event) {
        const stats = globalThis.__folioEditingGateStats;
        if (stats) {
          stats.hiddenEditorPhases[event.phase] += 1;
        }
      },
      onHiddenEditorStateCreate(event) {
        const stats = globalThis.__folioEditingGateStats;
        if (stats) {
          stats.hiddenStateCreations[event.reason] += 1;
        }
      },
      onLayoutComplete(event) {
        const stats = globalThis.__folioEditingGateStats;
        if (stats) {
          stats.layoutCompletions += 1;
          stats.layoutReasons[event.reason] += 1;
        }
      },
      onLayoutError(event) {
        const stats = globalThis.__folioEditingGateStats;
        if (stats) {
          stats.layoutErrors.push({
            message: event.message,
            reason: event.reason,
          });
        }
      },
      onLayoutPhase(event) {
        const stats = globalThis.__folioEditingGateStats;
        if (stats) {
          stats.layoutPhases[event.phase] += 1;
        }
      },
      onMeasureBlock() {
        const stats = globalThis.__folioEditingGateStats;
        if (stats) {
          stats.measureBlockCalls += 1;
        }
      },
      onMeasureBlockError(event) {
        const stats = globalThis.__folioEditingGateStats;
        if (stats) {
          stats.measureBlockErrors.push({
            blockIndex: event.blockIndex,
            blockKind: event.blockKind,
            message: event.message,
          });
        }
      },
      onReuseMeasure() {
        const stats = globalThis.__folioEditingGateStats;
        if (stats) {
          stats.reuseMeasureCalls += 1;
        }
      },
    };
  });
}

async function waitForLargeDocumentReady(browserPage: Page): Promise<void> {
  await browserPage.waitForSelector('[data-testid="folio-editor"]');
  await expect(
    browserPage.locator(PLAYGROUND_ERROR_STATUS_SELECTOR),
  ).toHaveCount(0);
  await browserPage.waitForFunction(
    (minPages) =>
      (globalThis.__folioEditingGateStats?.layoutCompletions ?? 0) >= 1 &&
      document.querySelectorAll(".layout-page").length >= minPages &&
      Boolean(
        globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView(),
      ),
    MIN_LARGE_DOC_PAGES,
  );
  await expect(
    browserPage
      .locator('.layout-page[data-page-index="0"] .layout-page-content')
      .first(),
  ).toBeVisible();
  await expect(
    browserPage
      .locator(`.layout-page[data-page-index="1"] ${PAINTED_START_SELECTOR}`)
      .first(),
  ).toBeAttached();
  await browserPage.evaluate(async () => {
    await document.fonts.ready;
  });
  await flushAnimationFrames(browserPage);
}

async function waitForFixtureDocumentReady(
  browserPage: Page,
  minPages: number,
): Promise<void> {
  await browserPage.waitForSelector('[data-testid="folio-editor"]');
  await expect(
    browserPage.locator(PLAYGROUND_ERROR_STATUS_SELECTOR),
  ).toHaveCount(0);
  await browserPage.waitForFunction(
    (requiredPages) =>
      (globalThis.__folioEditingGateStats?.layoutCompletions ?? 0) >= 1 &&
      document.querySelectorAll(".layout-page").length >= requiredPages &&
      Boolean(
        globalThis.__folioPlayground?.getEditorRef()?.getEditorRef()?.getView(),
      ),
    minPages,
  );
  await expect(
    browserPage.locator(".layout-page-content").first(),
  ).toBeVisible();
  await expect(
    browserPage.locator(".layout-page-content").first(),
  ).not.toHaveText("");
  await browserPage.evaluate(async () => {
    await document.fonts.ready;
  });
  await flushAnimationFrames(browserPage);
}

async function clickFirstParagraph(browserPage: Page): Promise<void> {
  await browserPage
    .locator(
      '.layout-page[data-page-index="0"] .layout-page-content .layout-paragraph',
    )
    .first()
    .click();
}

type WaitForTypedEditSettledOptions = {
  browserPage: Page;
  expectedDocTextLength: number;
  expectedDownstreamPmStart: number;
};

async function waitForTypedEditSettled({
  browserPage,
  expectedDocTextLength,
  expectedDownstreamPmStart,
}: WaitForTypedEditSettledOptions): Promise<void> {
  await expect
    .poll(() => readLiveDocTextLength(browserPage))
    .toBe(expectedDocTextLength);
  await expect
    .poll(() => readFirstPmStartOnRenderedPage(browserPage, 1))
    .toBe(expectedDownstreamPmStart);
  await browserPage.waitForFunction(
    () => (globalThis.__folioEditingGateStats?.layoutCompletions ?? 0) >= 1,
  );
  // Reading the document flushes the pending host write-back. Include
  // the resulting document echo in the edit budget.
  await browserPage.evaluate(() => {
    const editor = globalThis.__folioPlayground?.getEditorRef()?.getEditorRef();
    if (!editor) throw new Error("Missing editor after the edit");
    editor.getDocument();
  });
  await flushAnimationFrames(browserPage);
}

/**
 * Type `text` with the page clock paused, so every keystroke lands at the same
 * instant, then run the clock past the burst's last layout pass. The number of
 * passes then follows the scheduler's coalescing policy, not how long each
 * keystroke takes to handle on the machine. Layout stats restart at the
 * pause point. Requires `page.clock.install()` before navigation.
 */
async function typeBurstOnPausedClock(
  browserPage: Page,
  text: string,
  initialLength: number,
): Promise<void> {
  const pageNow = await browserPage.evaluate(() => Date.now());
  await browserPage.clock.pauseAt(pageNow + CLOCK_PAUSE_LEAD_MS);
  // The jump to the pause point fires pending timers; their work is not the burst's.
  try {
    await resetLayoutMeasurementStats(browserPage);
    let expectedLength = initialLength;
    for (const key of text) {
      await browserPage.keyboard.type(key);
      expectedLength += key.length;
      expect(await readLiveDocTextLength(browserPage)).toBe(expectedLength);
    }
    await browserPage.clock.runFor(BURST_SETTLE_MS);
  } finally {
    await browserPage.clock.resume();
  }
}

async function flushAnimationFrames(browserPage: Page): Promise<void> {
  await browserPage.evaluate(
    () =>
      new Promise<void>((resolve) => {
        requestAnimationFrame(() => {
          requestAnimationFrame(() => resolve());
        });
      }),
  );
}

async function readLayoutMeasurementStats(
  browserPage: Page,
): Promise<LayoutWorkStats> {
  const stats = await browserPage.evaluate(
    () => globalThis.__folioEditingGateStats,
  );
  if (!stats) {
    throw new Error("Expected layout measurement stats to be installed");
  }
  return stats;
}

async function resetLayoutMeasurementStats(browserPage: Page): Promise<void> {
  await browserPage.evaluate(() => {
    globalThis.__resetFolioEditingGateStats?.();
  });
}

async function readEditState(browserPage: Page) {
  return browserPage.evaluate(() => {
    const view = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    if (!view) throw new TypeError("Expected an editor for history checks");
    const { doc, selection } = view.state;
    return {
      text: doc.textContent,
      offset: doc.textBetween(0, selection.head, "").length,
      anchor: selection.anchor,
      head: selection.head,
    };
  });
}

async function readLiveDocTextLength(browserPage: Page): Promise<number> {
  return browserPage.evaluate(() => {
    const view = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    if (!view) {
      throw new Error("Expected a live ProseMirror EditorView");
    }
    return view.state.doc.textContent.length;
  });
}

function totalHiddenStateCreations(stats: LayoutWorkStats): number {
  return (
    stats.hiddenStateCreations.mount +
    stats.hiddenStateCreations["external-document"]
  );
}

async function readLayoutSnapshot(browserPage: Page): Promise<LayoutSnapshot> {
  return browserPage.evaluate((): LayoutSnapshot => {
    const layout = globalThis.__folioPlayground
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getLayout();

    if (!layout) {
      throw new Error("Expected a PagedEditor layout snapshot");
    }

    const round = (value: number | undefined) =>
      value === undefined ? undefined : Number(value.toFixed(3));

    return {
      pages: layout.pages.map((layoutPage) => ({
        fragments: layoutPage.fragments.map((fragment) => ({
          fromLine:
            fragment.kind === "paragraph" ? fragment.fromLine : undefined,
          fromRow: fragment.kind === "table" ? fragment.fromRow : undefined,
          height: round(fragment.height),
          kind: fragment.kind,
          pmEnd: fragment.pmEnd,
          pmStart: fragment.pmStart,
          toLine: fragment.kind === "paragraph" ? fragment.toLine : undefined,
          toRow: fragment.kind === "table" ? fragment.toRow : undefined,
          width: round(fragment.width),
          x: round(fragment.x) ?? 0,
          y: round(fragment.y) ?? 0,
        })),
        number: layoutPage.number,
      })),
    };
  });
}

async function readFirstPmStartOnRenderedPage(
  browserPage: Page,
  pageIndex: number,
): Promise<number> {
  const value = await browserPage
    .locator(
      `.layout-page[data-page-index="${pageIndex}"] ${PAINTED_START_SELECTOR}`,
    )
    .first()
    .getAttribute("data-pm-start");

  if (value === null) {
    throw new Error(`Expected page ${pageIndex} to expose PM position data`);
  }

  return Number(value);
}

async function readHiddenEditorHostInfo(browserPage: Page) {
  return browserPage.evaluate(() => {
    const host = document.querySelector<HTMLElement>(
      ".paged-editor__hidden-pm",
    );
    const wrapper = host?.parentElement;
    const pmRoot = host?.querySelector<HTMLElement>(".ProseMirror");
    if (!host || !wrapper || !pmRoot) {
      throw new Error("Expected hidden ProseMirror host to be mounted");
    }

    const wrapperStyle = getComputedStyle(wrapper);
    const hostStyle = getComputedStyle(host);
    return {
      hostAriaHidden: host.getAttribute("aria-hidden"),
      hostPosition: hostStyle.position,
      pmRootAriaHidden: pmRoot.getAttribute("aria-hidden"),
      pmRootAriaReadonly: pmRoot.getAttribute("aria-readonly"),
      pmRootAutocapitalize: pmRoot.getAttribute("autocapitalize"),
      pmRootAutocorrect: pmRoot.getAttribute("autocorrect"),
      pmRootRole: pmRoot.getAttribute("role"),
      pmRootSpellcheck: pmRoot.getAttribute("spellcheck"),
      pmRootTranslate: pmRoot.getAttribute("translate"),
      wrapperClass: wrapper.className,
      wrapperContain: wrapperStyle.contain,
      wrapperHeight: wrapperStyle.height,
      wrapperOverflow: wrapperStyle.overflow,
      wrapperWidth: wrapperStyle.width,
    };
  });
}
