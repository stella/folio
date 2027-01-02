#!/usr/bin/env bun
// Pull requests run the interaction specs their changed paths select; the
// merge queue runs the whole project, and every parity spec an owner names. A
// spec is selected when it loads a changed file (the import graph), or when a
// changed source file matches a glob of the owner that holds the spec (the map
// below: the playground bundles the product sources, so no import reaches them).
import { panic } from "better-result";
import { readFileSync } from "node:fs";
import path from "node:path";

import {
  INTERACTION_SPEC_IGNORE,
  INTERACTION_SPEC_MATCH,
} from "../tests/visual/interactionProject";
import {
  buildModuleGraph,
  changedTestPaths,
  type ModuleGraph,
} from "./ci-test-shards";

const REPO_ROOT = path.resolve(import.meta.dir, "..");

const LAYOUT_AND_PAINT = [
  "packages/core/src/layout-engine/**",
  "packages/core/src/layout-painter/**",
  "packages/core/src/display-list/**",
  "packages/core/src/layout-bridge/**",
] as const;

type InteractionSpecOwner = {
  /** Shipped sources whose change selects the owner's specs. */
  sources: readonly string[];
  /** Each interaction spec matches the specs of exactly one owner. */
  specs: readonly string[];
};

export const INTERACTION_SPEC_OWNERS = {
  tables: {
    sources: [...LAYOUT_AND_PAINT, "packages/*/src/**/*{table,Table}*"],
    specs: [
      "tests/visual/*table-*.interactions.spec.ts",
      "tests/visual/canonical-omitted-grid-cells.interactions.spec.ts",
    ],
  },
  pages: {
    sources: [
      ...LAYOUT_AND_PAINT,
      "packages/core/src/controller/preparePrint.ts",
      "packages/core/src/controller/readReviewState.ts",
      "packages/core/src/paged-layout/**",
      "packages/core/src/render-dom/**",
      "packages/core/src/fonts/**",
      "packages/core/src/shaping/**",
      "packages/core/src/text-shaping.ts",
      "packages/core/src/hyphenation.ts",
      "packages/core/src/watermark/**",
      "packages/core/src/utils/paintedScale.ts",
      "packages/fonts/**",
      "packages/react/src/paged-editor/**",
      "packages/react/src/styles/**",
      "packages/vue/src/components/**",
      "packages/vue/src/styles/**",
    ],
    specs: [
      "tests/visual/alt-chunk-placeholder.interactions.spec.ts",
      "tests/visual/canonical-cached-page-break.interactions.spec.ts",
      "tests/visual/canonical-picture-markup.interactions.spec.ts",
      "tests/visual/canonical-secondary-stories.interactions.spec.ts",
      "tests/visual/canonical-text-boxes.interactions.spec.ts",
      "tests/visual/canonical-toc.interactions.spec.ts",
      "tests/visual/change-margin-line.interactions.spec.ts",
      "tests/visual/print-chosen-view.interactions.spec.ts",
      "tests/visual/chart-previews.interactions.spec.ts",
      "tests/visual/formatting-change-bar.interactions.spec.ts",
      "tests/visual/layout-store-after-typing.interactions.spec.ts",
      "tests/visual/long-footnote.interactions.spec.ts",
      "tests/visual/minimum-font-size.interactions.spec.ts",
      "tests/visual/text-box-content.interactions.spec.ts",
      "tests/visual/typing-measure.interactions.spec.ts",
      "tests/visual/vue-*.interactions.spec.ts",
      "tests/visual/zoom-overlays.interactions.spec.ts",
      "tests/parity/hidden-editor-layout.spec.ts",
      "tests/parity/scroll-root.spec.ts",
    ],
  },
  review: {
    sources: [
      "packages/core/src/ai-suggestions/**",
      "packages/core/src/ai-edits/**",
      "packages/core/src/content-controls/**",
      "packages/core/src/redline*.ts",
      "packages/core/src/prosemirror/**/*{comment,Comment,suggestion,Suggestion,tracked,Tracked,revision,Revision}*",
      "packages/react/src/components/**",
      "packages/vue/src/components/**",
    ],
    specs: [
      "tests/visual/canonical-adapter-suggesting.interactions.spec.ts",
      "tests/visual/canonical-comment-boundaries.interactions.spec.ts",
      "tests/visual/canonical-suggestions.interactions.spec.ts",
      "tests/visual/comment-range-between-blocks.interactions.spec.ts",
      "tests/visual/content-control-lock-review.interactions.spec.ts",
      "tests/visual/context-menu-pointer-change.interactions.spec.ts",
      "tests/visual/markup-views.interactions.spec.ts",
      "tests/visual/suggested-comment-cards.interactions.spec.ts",
      "tests/visual/track-changes-before-first-click.interactions.spec.ts",
      "tests/parity/comment-threads-save.spec.ts",
      "tests/parity/content-control-widgets.spec.ts",
    ],
  },
  editing: {
    sources: [
      "packages/core/src/prosemirror/**",
      "packages/core/src/ops/**",
      "packages/core/src/managers/**",
      "packages/react/src/paged-editor/**",
      "packages/react/src/hooks/**",
      "packages/vue/src/composables/**",
    ],
    specs: [
      "tests/visual/canonical-context-menu-edits.interactions.spec.ts",
      "tests/visual/canonical-hyperlink.interactions.spec.ts",
      "tests/visual/canonical-inline-content-controls.interactions.spec.ts",
      "tests/visual/canonical-list-removal.interactions.spec.ts",
      "tests/visual/canonical-ruler-paragraph.interactions.spec.ts",
      "tests/visual/canonical-typing-over-markers.interactions.spec.ts",
      "tests/visual/composition-*.interactions.spec.ts",
      "tests/visual/editing-flows.spec.ts",
      "tests/visual/html-paste-equivalence.interactions.spec.ts",
      "tests/visual/ime-replacement.interactions.spec.ts",
      "tests/visual/interactions.spec.ts",
      "tests/visual/line-keys.interactions.spec.ts",
      "tests/visual/viewing-selection.interactions.spec.ts",
      "tests/parity/find-replace.spec.ts",
      "tests/parity/host-field-focus.spec.ts",
      "tests/parity/typing-over-comment.spec.ts",
    ],
  },
  saving: {
    sources: [
      "packages/docx-core/src/**",
      "packages/core/src/docx/**",
      "packages/core/src/fields/**",
      "packages/core/src/style-engine/**",
      "packages/core/src/style-sets/**",
    ],
    specs: [
      "tests/visual/document-builds.interactions.spec.ts",
      "tests/visual/nested-field-save.interactions.spec.ts",
      "tests/visual/paragraph-mark-style-save.interactions.spec.ts",
      "tests/visual/styled-paragraph-mark-save.interactions.spec.ts",
      "tests/parity/has-pending-changes.spec.ts",
      "tests/parity/save-roundtrip.spec.ts",
    ],
  },
  sessions: {
    sources: [
      "packages/core/src/canonical/**",
      "packages/core/src/controller/**",
      "packages/core/src/document-operations.ts",
      "packages/core/src/document-stories.ts",
    ],
    specs: [
      "tests/visual/canonical-browser-acceptances.interactions.spec.ts",
      "tests/visual/canonical-browser-history.interactions.spec.ts",
      "tests/visual/canonical-composition-cancellation.interactions.spec.ts",
      "tests/visual/canonical-evaluation-regressions.interactions.spec.ts",
      "tests/visual/canonical-room-tabs.interactions.spec.ts",
      "tests/visual/canonical-session.interactions.spec.ts",
      "tests/visual/canonical-story-operations.interactions.spec.ts",
      "tests/visual/canonical-timer-probe.interactions.spec.ts",
      "tests/visual/defer-view-first-key.interactions.spec.ts",
      "tests/parity/consecutive-compositions.spec.ts",
      "tests/parity/view-state-plugins.spec.ts",
    ],
  },
  shell: {
    sources: [
      "packages/playground/**",
      "packages/playground-vue/**",
      "packages/core/src/i18n/**",
      "packages/react/src/i18n/**",
      "packages/vue/src/i18n/**",
      "packages/core/src/panel-layout.ts",
      "packages/react/src/components/**",
      "packages/react/src/ui/**",
      "packages/vue/src/ui/**",
    ],
    specs: [
      "tests/visual/deferred-toolbar.interactions.spec.ts",
      "tests/visual/i18n-interactions.spec.ts",
      "tests/visual/locale-first-render.interactions.spec.ts",
      "tests/visual/one-row-toolbar.interactions.spec.ts",
      "tests/visual/panel-layout.interactions.spec.ts",
      "tests/visual/playground-*.interactions.spec.ts",
    ],
  },
  // The built VS Code bundle, driven by its own Playwright configuration.
  webview: {
    sources: [
      "packages/editor-web/src/**",
      "packages/editor-web/scripts/build.ts",
      "packages/editor-web/playwright.config.ts",
      "packages/core/src/panel-layout.ts",
      "packages/react/src/components/**",
      "packages/react/src/styles/**",
      "packages/react/src/ui/**",
    ],
    specs: ["packages/editor-web/tests/*.spec.ts"],
  },
} as const satisfies Record<string, InteractionSpecOwner>;

/**
 * Files that configure the run itself, not one spec: Playwright loads the
 * global setups by path and the web servers run the playground build, so no
 * import reaches them. Reaching any of these selects every spec.
 */
export const INTERACTION_RUNNER_FILES = [
  "playwright.config.ts",
  "tests/parity/previewSetup.ts",
  "tests/parity/playgroundSetup.ts",
  "scripts/canonical-interactions.ts",
  "scripts/check-browser-input-coverage.ts",
  "scripts/playground-build.ts",
] as const;

const isRunnerFile = (file: string) =>
  INTERACTION_RUNNER_FILES.some((runner) => runner === file);

// Tests and their fixtures never reach the playground bundle.
const UNSHIPPED =
  /(?:\.test\.[cm]?tsx?$|\/__tests__\/|\/__fixtures__\/|\.md$)/u;

const matchesAny = (globs: readonly string[], file: string) =>
  globs.some((glob) => new Bun.Glob(glob).match(file));

/** Parity specs run in the parity project, which holds every host's page. */
export const isParitySpec = (spec: string) => spec.startsWith("tests/parity/");

/** Specs of the VS Code bundle run in its package, which builds it first. */
export const isWebviewSpec = (spec: string) =>
  spec.startsWith("packages/editor-web/tests/");

const ownedSpec = (file: string) =>
  Object.values(INTERACTION_SPEC_OWNERS).some((owner) =>
    matchesAny(owner.specs, file),
  );

/** The interaction project's specs, the parity specs an owner names, and the
 *  specs of the VS Code bundle. */
export const interactionSpecs = (repoRoot = REPO_ROOT): string[] =>
  [
    ...new Bun.Glob("tests/{visual,parity}/**/*.spec.ts").scanSync({
      cwd: repoRoot,
    }),
    ...new Bun.Glob("packages/editor-web/tests/**/*.spec.ts").scanSync({
      cwd: repoRoot,
    }),
  ]
    .map((file) => file.split(path.sep).join("/"))
    .filter((file) =>
      isParitySpec(file)
        ? ownedSpec(file)
        : isWebviewSpec(file) ||
          (INTERACTION_SPEC_MATCH.test(file) &&
            !INTERACTION_SPEC_IGNORE.test(file)),
    )
    .toSorted();

const CODE_FILE = /\.[cm]?[jt]sx?$/u;

type SelectInteractionSpecsOptions = {
  changedFiles: readonly string[];
  specs: readonly string[];
  graph: ModuleGraph;
  repoRoot?: string;
};

export const selectInteractionSpecs = ({
  changedFiles,
  specs,
  graph,
  repoRoot = REPO_ROOT,
}: SelectInteractionSpecsOptions): string[] => {
  // Specs and the runner load fixtures by path, which no import records: test
  // code naming a changed fixture counts as changed.
  const fixtures = changedFiles
    .filter((file) => file.startsWith("tests/") && !CODE_FILE.test(file))
    .map((file) => path.basename(file));
  const fixtureReaders =
    fixtures.length === 0
      ? []
      : [...graph.codeFiles].filter((file) => {
          if (!file.startsWith("tests/") && !isRunnerFile(file)) return false;
          const source = readFileSync(path.join(repoRoot, file), "utf8");
          return fixtures.some((fixture) => source.includes(fixture));
        });
  const reached = new Set([...changedFiles, ...fixtureReaders]);
  const pending = [...reached];
  for (let file = pending.pop(); file !== undefined; file = pending.pop()) {
    for (const importer of graph.reverse.get(file) ?? []) {
      if (reached.has(importer)) continue;
      reached.add(importer);
      pending.push(importer);
    }
  }
  if ([...reached].some(isRunnerFile)) return [...specs];
  const shipped = changedFiles.filter((file) => !UNSHIPPED.test(file));
  const owned = Object.values(INTERACTION_SPEC_OWNERS).filter((owner) =>
    shipped.some((file) => matchesAny(owner.sources, file)),
  );
  return specs.filter(
    (spec) =>
      reached.has(spec) || owned.some((owner) => matchesAny(owner.specs, spec)),
  );
};

export const interactionModuleGraph = (
  specs: readonly string[],
  repoRoot = REPO_ROOT,
): ModuleGraph =>
  buildModuleGraph(repoRoot, [...specs, ...INTERACTION_RUNNER_FILES]);

const USAGE =
  "Usage: interaction-spec-owners.ts --base <commit> | --parity-specs";

// `--parity-specs` prints the parity specs the merge queue runs. `--base`
// prints a workflow step's output lines, space-separated paths:
// `specs=` for the interaction project, `parity_specs=` for the parity one and
// `webview_specs=` for the VS Code bundle, relative to its package.
if (import.meta.main) {
  const specs = interactionSpecs();
  if (process.argv.includes("--parity-specs")) {
    console.log(specs.filter(isParitySpec).join(" "));
  } else {
    const baseIndex = process.argv.indexOf("--base");
    const base = process.argv.at(baseIndex + 1);
    if (baseIndex === -1 || base === undefined || base.trim() === "")
      panic(USAGE);
    const changedFiles = changedTestPaths(base);
    const selected = selectInteractionSpecs({
      changedFiles,
      specs,
      graph: interactionModuleGraph(specs),
    });
    console.error(
      `Interaction specs: changed=${changedFiles.length} selected=${selected.length}/${specs.length}`,
    );
    console.log(
      `specs=${selected.filter((spec) => !isParitySpec(spec) && !isWebviewSpec(spec)).join(" ")}`,
    );
    console.log(`parity_specs=${selected.filter(isParitySpec).join(" ")}`);
    console.log(
      `webview_specs=${selected
        .filter(isWebviewSpec)
        .map((spec) => path.posix.relative("packages/editor-web", spec))
        .join(" ")}`,
    );
  }
}
