import { beforeAll, expect, setDefaultTimeout, test } from "bun:test";
import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import path from "node:path";

import playwrightConfig, { PLAYGROUND_SERVERS } from "../playwright.config";
import { scanTestTimeout } from "../test/scan-timeout";
import type { ModuleGraph } from "./ci-test-shards";
import {
  INTERACTION_RUNNER_FILES,
  INTERACTION_SPEC_OWNERS,
  interactionModuleGraph,
  interactionSpecs,
  isParitySpec,
  isWebviewSpec,
  selectInteractionSpecs,
} from "./interaction-spec-owners";

const REPO_ROOT = path.resolve(import.meta.dir, "..");

setDefaultTimeout(scanTestTimeout(30_000));

const trackedFiles = spawnSync("git", ["ls-files", "-z"], {
  cwd: REPO_ROOT,
  encoding: "utf8",
})
  .stdout.split("\0")
  .filter((file) => file !== "");

const specs = interactionSpecs();
let graph: ModuleGraph;

beforeAll(() => {
  graph = interactionModuleGraph(specs);
});

const select = (...changedFiles: string[]) =>
  selectInteractionSpecs({ changedFiles, specs, graph });

test("every interaction spec has exactly one owner", () => {
  expect(specs.length).toBeGreaterThan(0);
  const unowned = specs.flatMap((spec) => {
    const owners = Object.entries(INTERACTION_SPEC_OWNERS)
      .filter(([, owner]) =>
        owner.specs.some((glob) => new Bun.Glob(glob).match(spec)),
      )
      .map(([name]) => name);
    return owners.length === 1
      ? []
      : [`${spec}: ${owners.join(", ") || "none"}`];
  });
  expect(unowned).toEqual([]);
});

test("every owner glob matches a tracked file", () => {
  const unmatched = Object.entries(INTERACTION_SPEC_OWNERS).flatMap(
    ([name, owner]) =>
      [
        ...owner.sources.filter(
          (glob) =>
            !trackedFiles.some((file) => new Bun.Glob(glob).match(file)),
        ),
        ...owner.specs.filter(
          (glob) => !specs.some((spec) => new Bun.Glob(glob).match(spec)),
        ),
      ].map((glob) => `${name}: ${glob}`),
  );
  expect(unmatched).toEqual([]);
});

test("the runner files are every file the run loads by path", () => {
  const runnerFiles = new Set<string>(INTERACTION_RUNNER_FILES);
  expect(runnerFiles.has("playwright.config.ts")).toBe(true);
  expect(
    INTERACTION_RUNNER_FILES.filter((file) => !trackedFiles.includes(file)),
  ).toEqual([]);
  const setups = [playwrightConfig.globalSetup ?? []]
    .flat()
    .map((file) => path.relative(REPO_ROOT, path.resolve(REPO_ROOT, file)));
  expect(setups.length).toBeGreaterThan(0);
  const manifest = JSON.parse(
    readFileSync(path.join(REPO_ROOT, "package.json"), "utf8"),
  );
  const commands = [
    String(manifest.scripts["test:interactions"]),
    ...[PLAYGROUND_SERVERS ?? []].flat().map(({ command }) => command),
  ];
  const scripts = commands.flatMap((command) =>
    [...command.matchAll(/\bscripts\/[\w./-]+\.ts\b/gu)].map(([file]) => file),
  );
  expect(scripts.length).toBeGreaterThan(0);
  expect(
    [...setups, ...scripts].filter((file) => !runnerFiles.has(file)),
  ).toEqual([]);
});

test("a table painter change selects the table row break spec", () => {
  const selected = select("packages/core/src/layout-painter/renderTable.ts");
  expect(selected).toContain(
    "tests/visual/table-row-break.interactions.spec.ts",
  );
  expect(selected.length).toBeLessThan(specs.length);
});

test("a toolbar change selects the specs of the VS Code bundle", () => {
  const webview = specs.filter(isWebviewSpec);
  expect(webview).toContain("packages/editor-web/tests/webview.spec.ts");
  for (const file of [
    "packages/react/src/components/EditorBar.tsx",
    "packages/react/src/components/TrackingModePicker.tsx",
    "tests/support/editorToolbar.ts",
    "packages/editor-web/src/mount.tsx",
  ])
    expect(select(file)).toEqual(expect.arrayContaining(webview));
  expect(
    select("packages/core/src/layout-painter/renderTable.ts"),
  ).not.toContain("packages/editor-web/tests/webview.spec.ts");
});

test("a changed spec selects itself and a changed helper selects its importers", () => {
  expect(select("tests/visual/table-row-break.interactions.spec.ts")).toEqual([
    "tests/visual/table-row-break.interactions.spec.ts",
  ]);
  const helper = "tests/visual/canonicalTimerProbe.ts";
  const importers = [...(graph.reverse.get(helper) ?? [])].filter((file) =>
    specs.includes(file),
  );
  expect(importers.length).toBeGreaterThan(0);
  expect(select(helper)).toEqual(expect.arrayContaining(importers));
});

test("a runner change selects every spec and an unshipped change selects none by owner", () => {
  expect(select("tests/parity/playgroundSetup.ts")).toEqual(specs);
  expect(
    select("packages/core/src/layout-painter/renderTable.test.ts"),
  ).toEqual([]);
  expect(select("docs/browser-tests.md")).toEqual([]);
});

test("a changed fixture selects the specs that name it, or every spec when the runner does", () => {
  expect(select("tests/visual/fixtures/markup-views.docx")).toEqual([
    "tests/visual/markup-views.interactions.spec.ts",
  ]);
  expect(select("tests/visual/fixtures/sample.docx")).toEqual(specs);
});

// A spec that saves checks what both hosts write, which no unit test sees.
test("every parity spec that saves a document is owned and runs in the parity project", () => {
  const saving = trackedFiles.filter(
    (file) =>
      isParitySpec(file) &&
      file.endsWith(".spec.ts") &&
      /__folioParity\?\.save(?:Docx)?\(/u.test(
        readFileSync(path.join(REPO_ROOT, file), "utf8"),
      ),
  );
  expect(saving.length).toBeGreaterThan(0);
  expect(saving.filter((file) => !specs.includes(file))).toEqual([]);
  const parity = playwrightConfig.projects?.find(
    ({ name }) => name === "parity",
  );
  if (!(parity?.testIgnore instanceof RegExp))
    throw new Error("The parity project's exclusion is missing");
  const { testIgnore } = parity;
  expect(
    specs.filter(isParitySpec).filter((file) => testIgnore.test(file)),
  ).toEqual([]);
});

test("a serializer change selects the parity specs that save", () => {
  const selected = select(
    "packages/core/src/docx/serializer/blockSdtSerializer.ts",
  );
  expect(selected).toEqual(
    expect.arrayContaining([
      "tests/parity/has-pending-changes.spec.ts",
      "tests/parity/save-roundtrip.spec.ts",
    ]),
  );
  expect(
    select("packages/core/src/prosemirror/replacedAnnotations.ts"),
  ).toContain("tests/parity/typing-over-comment.spec.ts");
  expect(select("tests/parity/typing-over-comment.spec.ts")).toEqual([
    "tests/parity/typing-over-comment.spec.ts",
  ]);
});
