/**
 * Cross-adapter parity harness. Declares each spec body once and forks it per
 * adapter (React and Vue playgrounds, see playgroundHosts.ts), appending `[react]` / `[vue]` to the
 * title. Both playgrounds expose an identical `window.__folioParity` bridge
 * (see packages/playground/src/App.tsx and packages/playground-vue/src/App.vue),
 * so one spec body proves the two editors behave the same.
 *
 * The bridge is built only on `DocxEditorRef` members classified `paired` in
 * scripts/parity/parity.contract.json — the members that are real (not stubbed)
 * in both adapters.
 */

import { expect, type Page, test } from "@playwright/test";

import type { FolioParityBridge } from "../../packages/playground-vue/src/parityBridge";
import { PLAYGROUND_PORTS } from "./playgroundHosts";

declare global {
  // Window augmentation requires an interface (declaration merging).
  // eslint-disable-next-line typescript/consistent-type-definitions
  interface Window {
    __folioParity?: FolioParityBridge;
  }
}

export type AdapterFixture = {
  /** Stable identifier — appears in the test title. */
  name: "react" | "vue";
  /** Playground origin for this adapter. */
  baseUrl: string;
};

// The same ports playwright.config.ts starts the playgrounds on.
const reactPort = PLAYGROUND_PORTS.react;
const vuePort = PLAYGROUND_PORTS.vue;

export const VUE_ADAPTER = {
  name: "vue",
  baseUrl: `http://localhost:${vuePort}`,
} as const satisfies AdapterFixture;

const ADAPTERS: AdapterFixture[] = [
  { name: "react", baseUrl: `http://localhost:${reactPort}` },
  VUE_ADAPTER,
];

/** The pages container both adapters paint into (React + Vue share the class). */
const PAGES_SELECTOR = ".paged-editor__pages";
const DEFAULT_FIXTURE = "sample.docx";

/**
 * Navigate to the adapter playground with `?file=<fixture>`, wait for the pages
 * container, and poll until at least one page has been laid out through the
 * shared bridge.
 */
export async function openEditor(
  page: Page,
  adapter: AdapterFixture,
  fixture = DEFAULT_FIXTURE,
): Promise<void> {
  await openEditorAt(page, `${adapter.baseUrl}/?file=${fixture}`);
}

/** {@link openEditor} on the canonical session, named in the URL. */
export async function openCanonicalEditor(
  page: Page,
  adapter: AdapterFixture,
  fixture = DEFAULT_FIXTURE,
  mode: "editing" | "suggesting" = "editing",
): Promise<void> {
  await openEditorAt(
    page,
    `${adapter.baseUrl}/?session=canonical&file=${fixture}${mode === "suggesting" ? "&mode=suggesting" : ""}`,
  );
}

async function openEditorAt(page: Page, url: string): Promise<void> {
  await page.goto(url);
  await page.waitForSelector(PAGES_SELECTOR, { timeout: 30_000 });
  await expect
    .poll(
      () => page.evaluate(() => window.__folioParity?.getTotalPages() ?? 0),
      {
        timeout: 30_000,
      },
    )
    .toBeGreaterThan(0);
}

/**
 * Force-create the deferred editor view and wait until the live ProseMirror
 * view exists — required before any bridge method that touches editor state
 * (insertText, boldFirstWord, getDocumentText).
 */
export async function ensureLiveView(page: Page): Promise<void> {
  await expect
    .poll(
      () =>
        page.evaluate(() => {
          const bridge = window.__folioParity;
          if (!bridge) return false;
          if (!bridge.hasView()) bridge.ensureView();
          return bridge.hasView();
        }),
      {
        timeout: 30_000,
      },
    )
    .toBe(true);
}

/** Declare a spec once; run it once per adapter with a `[<adapter>]` suffix. */
export function forEachAdapter(
  title: string,
  body: (adapter: AdapterFixture, args: { page: Page }) => Promise<void>,
): void {
  for (const adapter of ADAPTERS) {
    // Playwright requires the first arg to be a literal destructuring pattern.
    test(`${title} [${adapter.name}]`, ({ page }) => body(adapter, { page }));
  }
}

/** For the few behaviours that are the browser engine's own. */
export const isWebKit = (page: Page): boolean =>
  page.context().browser()?.browserType().name() === "webkit";

export { expect };
