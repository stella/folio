import { defineConfig } from "@playwright/test";

import { PLAYGROUND_HOSTS } from "./tests/parity/playgroundHosts";
import { withBoundedProtocolCapture } from "./tests/support/playwrightProtocolCapture";
import { PINNED_BROWSER_INPUT_TAG } from "./tests/visual/browserInputRegressions";
import {
  INTERACTION_SPEC_IGNORE,
  INTERACTION_SPEC_MATCH,
} from "./tests/visual/interactionProject";

const vuePlaygroundPort = new URL(PLAYGROUND_HOSTS.vue).port;

const managedConfig = defineConfig({
  globalSetup: [
    "./tests/parity/previewSetup.ts",
    "./tests/parity/playgroundSetup.ts",
  ],
  testDir: "./tests/visual",
  // Bun unit tests share helper directories; browser projects discover only specs.
  testMatch: /\.spec\.ts$/u,
  // A stray test.only must fail CI instead of silently running one test.
  forbidOnly: !!process.env["CI"],
  timeout: 30_000,
  expect: {
    toHaveScreenshot: {
      maxDiffPixelRatio: 0.01, // 1% pixel tolerance (sub-pixel font rounding)
      threshold: 0.2, // per-pixel color sensitivity
      animations: "disabled",
    },
  },
  use: {
    baseURL: PLAYGROUND_HOSTS.react,
    browserName: "chromium",
    viewport: { width: 1280, height: 900 },
    // Consistent rendering across machines
    deviceScaleFactor: 2,
    colorScheme: "light",
  },
  // CI compares editor state, work counts and same-browser geometry.
  // Cross-machine screenshot baselines and latency profiles stay manual.
  //
  // The `parity` project runs the cross-adapter specs in `tests/parity` against
  // both the React (4200) and Vue (4201) playgrounds; `vue` runs only the Vue
  // fork of each parity spec.
  projects: [
    {
      name: "interactions",
      use: { trace: "retain-on-failure", screenshot: "only-on-failure" },
      testMatch: INTERACTION_SPEC_MATCH,
      testIgnore: INTERACTION_SPEC_IGNORE,
    },
    {
      name: "browser-input-pinned",
      use: { trace: "retain-on-failure", screenshot: "only-on-failure" },
      testMatch: /browser-input-fuzz\.interactions\.spec\.ts/u,
      grep: new RegExp(PINNED_BROWSER_INPUT_TAG, "u"),
      // The replays live in one file; sharding splits them per test only
      // when the project runs its tests independently of each other.
      fullyParallel: true,
      workers: 1,
    },
    {
      name: "browser-fuzzer",
      use: { trace: "retain-on-failure", screenshot: "only-on-failure" },
      testMatch: /(?:canonical-)?browser-input-fuzz\.interactions\.spec\.ts/u,
    },
    {
      name: "interleaving-fuzzer",
      use: { trace: "retain-on-failure", screenshot: "only-on-failure" },
      testMatch: /ai-human-interleaving-fuzz\.interactions\.spec\.ts/u,
    },
    // Measure/paint parity compares two numbers read from the SAME browser in
    // the same layout pass, so unlike the screenshot baselines it cannot go
    // flaky on cross-machine font rendering, and it is safe to gate CI on.
    {
      name: "measure-parity",
      testMatch: /measure(?:-backend)?-parity\.spec\.ts/u,
    },
    // Report-only second-engine evidence. These never join a gating lane: the
    // nightly webkit workflow runs `webkit-layout-parity` and records
    // differences. `engine-layout-record` writes the Chromium reference that
    // the same job's WebKit run compares against.
    {
      name: "webkit-layout-parity",
      testMatch: /engine-layout-parity\.spec\.ts/u,
      use: { browserName: "webkit" },
    },
    {
      name: "webkit-measure-backend",
      testMatch: /measure-backend-parity\.spec\.ts/u,
      use: { browserName: "webkit" },
    },
    // Cross-adapter specs whose behavior depends on the browser engine.
    {
      name: "webkit-parity",
      testDir: "./tests/parity",
      testMatch:
        /(?:host-field-focus|toolbar-overlay|side-panels|scroll-root)\.spec\.ts/u,
      use: { browserName: "webkit" },
    },
    {
      name: "engine-layout-record",
      testMatch: /engine-layout-parity\.spec\.ts/u,
    },
    { name: "rendering", testMatch: /rendering\.spec\.ts/u },
    {
      name: "performance",
      use: { trace: "retain-on-failure", screenshot: "only-on-failure" },
      testMatch: /editing-performance\.spec\.ts/u,
    },
    // Report-only: typing latency in long documents.
    { name: "typing-latency", testMatch: /typing-latency\.spec\.ts/u },
    // Report-only: typing, open and save times on both editing engines, run
    // by the engine measurements workflow.
    {
      name: "engine-measurements",
      testMatch: /engine-measurements\.spec\.ts/u,
    },
    {
      name: "parity",
      testDir: "./tests/parity",
      testIgnore: /(?:cross-host|host-api)-flow\.spec\.ts/u,
    },
    {
      name: "parity-fuzzer",
      testDir: "./tests/parity",
      testMatch: /(?:cross-host|host-api)-flow\.spec\.ts/u,
    },
    {
      name: "vue",
      testDir: "./tests/parity",
      grep: /\[vue\]/u,
      testIgnore: /(?:cross-host|host-api)-flow\.spec\.ts/u,
    },
  ],
  // Build fresh workspace sources before serving static previews. Never reuse
  // an existing server: it could be a dev server that reloads on dependency discovery.
  webServer: [
    {
      command:
        "bun scripts/playground-build.ts packages/playground && bun --filter @stll/playground preview",
      stdout: "pipe",
      stderr: "pipe",
      url: PLAYGROUND_HOSTS.react,
      reuseExistingServer: false,
      timeout: 120_000,
    },
    {
      command:
        "bun scripts/playground-build.ts packages/playground-vue && bun --filter @stll/playground-vue preview",
      env: {
        FOLIO_PLAYGROUND_PORT: String(vuePlaygroundPort),
      },
      stdout: "pipe",
      stderr: "pipe",
      url: PLAYGROUND_HOSTS.vue,
      reuseExistingServer: false,
      timeout: 120_000,
    },
  ],
});

export const PLAYGROUND_SERVERS = managedConfig.webServer;

const serverMode =
  process.env["FOLIO_PLAYGROUND_SERVER_MODE"] ?? "managed-preview";
if (serverMode !== "managed-preview" && serverMode !== "existing-preview") {
  throw new TypeError(`Unknown playground server mode: ${serverMode}`);
}
export const PLAYGROUND_SERVER_MODE = serverMode;

export default withBoundedProtocolCapture(
  defineConfig({
    ...managedConfig,
    webServer: serverMode === "managed-preview" ? PLAYGROUND_SERVERS : [],
  }),
);
