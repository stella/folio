/**
 * Runtime smoke over the PACKED @stll/folio-* tarballs.
 *
 * The build gate (`packaged-consumer-build.ts`) proves a production `vite build`
 * RESOLVES everything the tarballs reference. This spec proves the built output
 * RUNS: it drives the served consumer app (`app.tsx`) in a real browser and
 * fails on any console error, catching the two runtime-only failure classes the
 * build gate is blind to:
 *
 *   1. A font-metrics worker that resolves at build time but fails to
 *      spawn/execute at runtime. The worker is a flag-gated, best-effort cache
 *      pre-warm — NOT on the critical layout path — so a rendered page proves
 *      nothing about it. The app enables the flag and exposes a real worker
 *      round-trip; a width only comes back if the shipped worker actually
 *      spawned, ran, and replied.
 *   2. UI strings missing from the shipped runtime catalog. use-intl reports a
 *      missing `t("...")` key as `IntlError: MISSING_MESSAGE` via its default
 *      `console.error` handler, which the console net below turns into a failure.
 *
 * Every console message and pageerror for the whole session is collected;
 * error-level output fails the run, and the `/MISSING_MESSAGE|IntlError/` and
 * `/worker/i` patterns must never appear at ANY level.
 */

import { expect, test } from "@playwright/test";
import type { ConsoleMessage } from "@playwright/test";

import type { DocxProjectionWire } from "@stll/docx-core/projection";

import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";
import type { mountHostEditor } from "./src/host-editor";

declare global {
  var __folioSmoke:
    | {
        getEditorRef: () => DocxEditorRef | null;
        measureRoundTrip: () => Promise<{ width: number; alive: boolean }>;
        projectFixture: () => Promise<DocxProjectionWire>;
        projectionSchemaVersion: () => Promise<number>;
        hostEditor: ReturnType<typeof mountHostEditor>;
      }
    | undefined;
}

type CapturedMessage = { level: string; text: string };

const MISSING_MESSAGE_PATTERN = /MISSING_MESSAGE|IntlError/u;
const WORKER_PATTERN = /worker/iu;

test("packaged consumer mounts, lays out via the worker, and logs no errors", async ({
  page,
}) => {
  const messages: CapturedMessage[] = [];
  const pageErrors: string[] = [];

  page.on("console", (message: ConsoleMessage) => {
    messages.push({ level: message.type(), text: message.text() });
  });
  page.on("pageerror", (error) => {
    pageErrors.push(error.stack ?? error.message);
  });

  await page.goto("/");

  // --- Surface 1: the editor mounts and lays out. ---------------------------
  await page.waitForSelector('[data-testid="folio-editor"]', {
    timeout: 20_000,
  });
  await page.waitForFunction(
    () => document.querySelectorAll(".layout-page").length >= 1,
    undefined,
    {
      timeout: 20_000,
    },
  );
  await page.evaluate(() => document.fonts.ready);

  const projection = await page.evaluate(() =>
    globalThis.__folioSmoke?.projectFixture(),
  );
  const schemaVersion = await page.evaluate(() =>
    globalThis.__folioSmoke?.projectionSchemaVersion(),
  );
  expect(
    schemaVersion,
    "packed package must expose its projection schema",
  ).toBeDefined();
  expect(
    projection?.[0],
    "packed DOCX projection schema must load through WASM",
  ).toBe(schemaVersion);
  expect(
    projection?.[1].length ?? 0,
    "fixture must contain projected paragraphs",
  ).toBeGreaterThan(0);

  // A painted page with real geometry: paged layout ran to completion.
  const pageBox = await page.locator(".layout-page").first().boundingBox();
  expect(pageBox, "a page must be painted").not.toBeNull();
  expect(pageBox?.width ?? 0).toBeGreaterThan(0);
  expect(pageBox?.height ?? 0).toBeGreaterThan(0);

  // --- Worker: a genuine round-trip through the shipped worker. -------------
  // Layout has already exercised the real worker-construction path via
  // `prefetchMeasurement` (the flag is on). This drives one more measurement and
  // asserts the worker returned a width: proof it spawned, ran, and replied. On
  // a broken worker this width never lands and `alive` flips false.
  const worker = await page.evaluate(() =>
    globalThis.__folioSmoke?.measureRoundTrip(),
  );
  expect(worker, "smoke hook must be installed").toBeDefined();
  expect(worker?.alive, "worker proxy must not have errored out").toBe(true);
  expect(
    worker?.width ?? -1,
    "worker must return a measured width > 0",
  ).toBeGreaterThan(0);

  // --- TIFF: the decoding worker ships with its decoder and runs. ----------
  const tiff = await page.evaluate(() =>
    globalThis.__folioSmoke?.convertTiff(),
  );
  expect(tiff?.pixels, "the TIFF worker must decode both pixels").toBe(2);
  expect(tiff?.dataUrl.startsWith("data:image/png;")).toBe(true);

  // --- Hyphenation: the dictionary data files ship and are fetched. --------
  const hyphenation = await page.evaluate(() =>
    globalThis.__folioSmoke?.loadHyphenation(),
  );
  expect(hyphenation, "the en-US dictionary must load from its data file").toBe(
    "loaded",
  );

  // --- Surface 2: the toolbar renders (chrome + catalog strings). -----------
  await expect(page.getByRole("toolbar").first()).toBeVisible();
  await expect(page.getByRole("button", { name: "Tučné" })).toBeVisible();

  // --- Surface 3: a popover surface opens (context menu on a paragraph). -----
  // Force the deferred ProseMirror view to materialise so the document body is
  // interactive, then right-click to open the text editing menu.
  await page.evaluate(() => {
    globalThis.__folioSmoke?.getEditorRef()?.ensureEditorView({ focus: true });
  });
  await page.waitForFunction(
    () => !!globalThis.__folioSmoke?.getEditorRef()?.getEditorRef()?.getView(),
    undefined,
    { timeout: 10_000 },
  );

  const identities = await page.evaluate(async () => {
    const smoke = globalThis.__folioSmoke;
    const view = smoke?.getEditorRef()?.getEditorRef()?.getView();
    if (!smoke || !view) throw new Error("Folio view is unavailable");
    return smoke.hostEditor.identities(view);
  });
  expect(identities).toEqual({
    schema: true,
    node: true,
    state: true,
    view: true,
    transform: true,
  });

  const folioIdentity = await page.evaluateHandle(() => {
    const view = globalThis.__folioSmoke
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    const paragraph = document.querySelector(
      ".layout-page-content .layout-paragraph",
    );
    if (!view || !paragraph) throw new Error("Folio content is unavailable");
    return { view, dom: view.dom, paragraph };
  });

  // The host remains editable and owns shortcuts outside the Folio root.
  const host = page.locator("#host-editor .ProseMirror");
  await host.click();
  await page.keyboard.press("End");
  await page.keyboard.type(" works");
  await expect(host).toHaveText("Host text works");
  const hostIsolation = await page.evaluate((identity) => {
    const smoke = globalThis.__folioSmoke;
    if (!smoke) throw new Error("Smoke hook is unavailable");
    const hostView = smoke.hostEditor.view;
    const event = new KeyboardEvent("keydown", {
      key: "f",
      ctrlKey: true,
      metaKey: true,
      bubbles: true,
      cancelable: true,
    });
    hostView.dom.dispatchEvent(event);
    const folioView = smoke.getEditorRef()?.getEditorRef()?.getView();
    if (!folioView) throw new Error("Folio view is unavailable");
    return {
      intercepted: event.defaultPrevented,
      hostText: smoke.hostEditor.text(),
      yjsText: smoke.hostEditor.yjsText(),
      sameView: folioView === identity.view,
      sameViewDom: folioView.dom === identity.dom && identity.dom.isConnected,
      sameParagraph:
        document.querySelector(".layout-page-content .layout-paragraph") ===
          identity.paragraph && identity.paragraph.isConnected,
      hostCaret: getComputedStyle(hostView.dom).caretColor,
      hostColor: getComputedStyle(hostView.dom).color,
      hostOutline: getComputedStyle(hostView.dom).outlineWidth,
    };
  }, folioIdentity);
  expect(hostIsolation.intercepted).toBe(false);
  expect(hostIsolation.hostText).toBe("Host text works");
  expect(hostIsolation.yjsText).toBe("Host Yjs");
  expect(
    hostIsolation.sameView,
    "host interaction must preserve the Folio view",
  ).toBe(true);
  expect(
    hostIsolation.sameViewDom,
    "host interaction must preserve the editor DOM",
  ).toBe(true);
  expect(
    hostIsolation.sameParagraph,
    "host interaction must preserve painted content",
  ).toBe(true);
  expect(hostIsolation.hostCaret).toBe("rgb(12, 34, 56)");
  expect(hostIsolation.hostColor).toBe("rgb(12, 34, 56)");
  expect(hostIsolation.hostOutline).toBe("3px");
  await folioIdentity.dispose();

  // Typing goes through the editor's default engine, the canonical session. A
  // document edit schedules a repaint that replaces layout nodes, so wait for
  // the painted text, not the model.
  const insertedText = "Folio edit ";
  const viewBeforeEdit = await page.evaluateHandle(() => {
    const view = globalThis.__folioSmoke
      ?.getEditorRef()
      ?.getEditorRef()
      ?.getView();
    if (!view) throw new Error("Folio view is unavailable");
    return view;
  });
  const editedParagraph = page
    .locator(".layout-page-content .layout-paragraph")
    .first();
  await editedParagraph.click();
  await page.keyboard.type(insertedText);
  await expect(editedParagraph).toContainText(insertedText);
  const folioEdit = await page.evaluate(
    ({ view, text }) => {
      const current = globalThis.__folioSmoke
        ?.getEditorRef()
        ?.getEditorRef()
        ?.getView();
      return {
        edited: current?.state.doc.textContent.includes(text) ?? false,
        sameView: current === view && view.dom.isConnected,
      };
    },
    { view: viewBeforeEdit, text: insertedText },
  );
  await viewBeforeEdit.dispose();
  expect(folioEdit).toEqual({ edited: true, sameView: true });

  const paragraph = page
    .locator(".layout-page-content .layout-paragraph")
    .first();
  await paragraph.click();
  await paragraph.click({ button: "right" });
  const menu = page.locator('[role="menu"][aria-label="Text editing menu"]');
  await expect(menu).toBeVisible({ timeout: 5_000 });
  await page.keyboard.press("Escape");
  await expect(menu).toBeHidden();

  const journal = await page.evaluate(() => {
    const ref = globalThis.__folioSmoke?.getEditorRef();
    const editor = ref?.getEditor();
    const revision = editor?.getCanonicalCommittedVersion();
    if (!ref || !editor || !revision) throw new Error("Missing editor session");
    const versions: number[] = [];
    const mirror = ref.observeCanonicalSaves({
      onCommit: (batch) => versions.push(batch.version),
      onError: (reason) => {
        throw reason;
      },
    });
    if (!mirror) throw new Error("Missing save observer");
    try {
      const initial = mirror.snapshot.version;
      const edit = editor.applyCanonicalSectionProperties(
        { marginLeft: 1237 },
        { section: "all", revision },
      );
      const stale = editor.applyCanonicalSectionProperties(
        { marginLeft: 1238 },
        { section: "all", revision },
      );
      return {
        edit: edit?.status,
        stale: stale?.status,
        versions: versions.map((version) => version - initial),
        acknowledgedStale: mirror.acknowledge(initial),
        dirty: ref.hasPendingChanges(),
        acknowledged: mirror.acknowledge(initial + 1),
        pending: ref.hasPendingChanges(),
      };
    } finally {
      mirror.dispose();
    }
  });
  expect(journal).toEqual({
    edit: "applied",
    stale: "refused",
    versions: [1],
    acknowledgedStale: false,
    dirty: true,
    acknowledged: true,
    pending: false,
  });

  // --- Console net: the whole-session assertions. ---------------------------
  const errorLevel = messages.filter((m) => m.level === "error");
  expect(errorLevel, `console error(s): ${JSON.stringify(errorLevel)}`).toEqual(
    [],
  );
  expect(pageErrors, `pageerror(s): ${JSON.stringify(pageErrors)}`).toEqual([]);

  const intlHits = messages.filter((m) => MISSING_MESSAGE_PATTERN.test(m.text));
  expect(
    intlHits,
    `missing-message log(s): ${JSON.stringify(intlHits)}`,
  ).toEqual([]);

  const workerHits = messages.filter((m) => WORKER_PATTERN.test(m.text));
  expect(workerHits, `worker log(s): ${JSON.stringify(workerHits)}`).toEqual(
    [],
  );
});
