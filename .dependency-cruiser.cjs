const WORKSPACE_DEPENDENCIES = require("./scripts/workspace-dependency-policy.json");

const PHYSICAL_DEPENDENCY_TYPES = ["local"];
// A cross-package import that uses the target's package name is legitimate
// however dependency-cruiser's resolver reached the file on disk: through the
// workspace's node_modules symlink ("aliased-workspace") or through the
// tsconfig "paths" entry that maps that same package name ("aliased-tsconfig-
// paths", e.g. "@stll/folio-core/*" -> "packages/core/src/*"). dependency-
// cruiser tags "aliased-tsconfig-paths" purely because the specifier matched
// some `paths` key, with no check that the key is a package name; treating it
// as equivalent to "aliased-workspace" is only sound because
// check-tsconfig-package-aliases.ts (run as part of check:dependencies)
// separately proves every `paths` entry in tsconfig.depcruise.json is a real
// workspace package name pointing into that package's own src. A relative
// path carries neither tag and stays caught by "*-uses-package-contracts".
const PACKAGE_NAME_DEPENDENCY_TYPES = [
  "aliased-workspace",
  "aliased-tsconfig-paths",
];

const workspaceNames = Object.keys(WORKSPACE_DEPENDENCIES);
const workspaceModules = Object.fromEntries(
  workspaceNames.map((workspace) => [
    workspace,
    require(`./packages/${workspace}/package.json`).name,
  ]),
);

const workspacePath = (workspace) => `^packages/${workspace}(?:/|$)`;
const workspaceTargetPattern = (workspaces) => {
  const packageDirectories = workspaces.join("|");
  const packageNames = workspaces
    .map((workspace) => workspaceModules[workspace].replaceAll("/", "\\/"))
    .join("|");
  return [
    `^packages/(?:${packageDirectories})(?:/|$)`,
    `^(?:${packageNames})(?:/|$)`,
  ];
};

const closedWorkspaceRules = Object.entries(WORKSPACE_DEPENDENCIES).flatMap(
  ([source, allowedTargets]) => {
    const otherWorkspaces = workspaceNames.filter(
      (workspace) => workspace !== source,
    );
    const forbiddenTargets = otherWorkspaces.filter(
      (workspace) => !allowedTargets.includes(workspace),
    );
    const rules = [
      {
        name: `${source}-uses-package-contracts`,
        comment:
          "Cross-package source access must use the target package name, never a relative path or TypeScript alias.",
        severity: "error",
        from: { path: workspacePath(source) },
        to: {
          path: `^packages/(?:${otherWorkspaces.join("|")})(?:/|$)`,
          dependencyTypes: PHYSICAL_DEPENDENCY_TYPES,
          dependencyTypesNot: PACKAGE_NAME_DEPENDENCY_TYPES,
        },
      },
    ];

    if (forbiddenTargets.length > 0) {
      rules.push({
        name: `${source}-workspace-dependencies`,
        comment:
          "Workspace packages may depend only on their explicitly owned lower layers.",
        severity: "error",
        from: { path: workspacePath(source) },
        to: { path: workspaceTargetPattern(forbiddenTargets) },
      });
    }

    return rules;
  },
);

const coreSource = (directory) => `^packages/core/src/${directory}(?:/|$)`;

/**
 * Modules a paint backend must not see. A backend that can read the layout
 * engine can quietly grow a second opinion about where something goes, which
 * is the exact divergence the display list exists to prevent: whatever a
 * backend needs has to be added to the display list, where every backend sees
 * it, rather than fetched behind the seam.
 */
const LAYOUT_OWNED_SOURCES = [
  "layout-engine",
  "layout-painter",
  "layout-bridge",
  "paged-layout",
  "prosemirror",
  "controller",
  "canonical",
  "docx",
  "ai-edits",
  "compare",
  // The producer knows about layout by design, so reaching it is reaching
  // layout one step removed.
  "display-list/build",
].map(coreSource);

const paintBackendRules = [
  {
    name: "paint-backends-read-only-the-display-list",
    comment:
      "The PDF and display-list DOM backends may not reach into layout: a fact a backend needs belongs in the display list, where both backends see it.",
    severity: "error",
    // A backend's own test builds the display list it then paints, so it
    // reaches the producer by design; the rule is about the backend itself.
    from: {
      path: [coreSource("pdf"), coreSource("display-list/dom")],
      pathNot: "\\.test\\.ts$",
    },
    to: {
      path: LAYOUT_OWNED_SOURCES,
      dependencyTypes: PHYSICAL_DEPENDENCY_TYPES,
    },
  },
  {
    name: "display-list-types-stay-pure-data",
    comment:
      "The paint IR is serializable data: it may not import anything from core.",
    severity: "error",
    from: { path: "^packages/core/src/display-list/types\\.ts$" },
    to: {
      path: "^packages/core/src/",
      dependencyTypes: PHYSICAL_DEPENDENCY_TYPES,
    },
  },
];

/**
 * The document model and its operations run in editors, servers and sequencers.
 * A framework dependency anywhere in docx-core would tie that portable model
 * to one host, including through an erased type-only import.
 */
const documentModelRules = [
  {
    name: "docx-core-stays-framework-free",
    comment:
      "@stll/docx-core is independent of editor frameworks; it may not import ProseMirror.",
    severity: "error",
    from: { path: workspacePath("docx-core") },
    to: { path: "(^|/)prosemirror-" },
  },
];

const testSupportPath = "(^|/)__tests__(?:/|$)";
// Match the test and fixture exclusions in check-package-dependencies.ts.
const nonProductionSources = [
  testSupportPath,
  "(^|/)(?:__fixtures__|fixtures|__snapshots__)(?:/|$)",
  "\\.(?:test|spec|tear)\\.[^/]+$",
];
const productionEditorSource = {
  path: "^packages/(?:core|react|vue)/src/",
  pathNot: nonProductionSources,
};
const noProductionTestSupportRule = {
  name: "production-editor-source-does-not-import-test-support",
  comment:
    "Published core, React, and Vue source must not depend on test support.",
  severity: "error",
  from: productionEditorSource,
  to: { path: testSupportPath },
};

const noProductionReferenceEditorRule = {
  name: "production-editor-source-cannot-reach-reference-editor",
  comment:
    "Reference revision resolution must stay outside the production editor dependency graph, including behind intermediary modules.",
  severity: "error",
  from: productionEditorSource,
  to: {
    path: "^packages/core/src/__tests__/reference-editor(?:/|$)",
    reachable: true,
  },
};

const noRetiredRevisionResolverRule = {
  name: "editor-source-cannot-reach-retired-revision-resolvers",
  comment:
    "Canonical model operations own revision resolution. The old whole-story resolver paths are reserved for the reference editor.",
  severity: "error",
  from: productionEditorSource,
  to: {
    path: [
      "^(?:packages/core/src/|@stll/folio-core/)internal/(?:wholeStoryRevisionResolution|revisionResolution(?:Inline|Tracking|Edits|Step))(?:\\.ts)?$",
      "^(?:packages/core/src/|@stll/folio-core/)prosemirror/commands/(?:resolveAllTableChanges|resolveNodePropertyChangeAttrs|tableCellMergeResolution|tableMergeFoldDecisions)(?:\\.ts)?$",
      "^(?:packages/core/src/|@stll/folio-core/)prosemirror/(?:rejoinRunCarriers|runPropertyChangeResolution)(?:\\.ts)?$",
    ],
    reachable: true,
  },
};

const useDedicatedReviewReadersRule = {
  name: "editor-source-uses-dedicated-review-readers",
  comment:
    "Editor source uses the dedicated readers. The comments command path is kept for existing consumers.",
  severity: "error",
  from: productionEditorSource,
  to: {
    path: [
      "^packages/core/src/prosemirror/commands/comments\\.ts$",
      "^@stll/folio-core/prosemirror/commands/comments(?:\\.ts)?$",
    ],
  },
};

/**
 * Type-only edges are excluded on both ends of a cycle (the closing edge via
 * `dependencyTypesNot`, the rest of the loop via `viaOnly.dependencyTypesNot`)
 * because a type-only import is erased at build time and can never close a
 * runtime cycle: a loop with even one type-only edge only exists in the type
 * graph. This exclusion needs dependency-cruiser's tsc-backed extractor to tag
 * edges "type-only", which in turn needs a working `import("typescript")`
 * from inside dependency-cruiser's own install location; under this repo's
 * isolated node_modules layout that resolution fails on its own (the package
 * resolves through a store symlink whose real path has no ancestor
 * "typescript"). `scripts/lib/depcruise-typescript-preload.mjs`, loaded via
 * `NODE_OPTIONS` in the `check:dependencies` script, repairs that resolution
 * for both the CommonJS and ESM path so the extractor activates.
 */
const noCircularRuntimeImportsRule = {
  name: "no-circular",
  comment:
    "Runtime import cycles create load-order hazards and defeat tree-shaking. " +
    "Type-only edges are excluded because they disappear at build time and never " +
    "cause a runtime cycle; break the remaining cycle by extracting the shared piece.",
  severity: "error",
  from: { path: "^packages/[^/]+/src/" },
  to: {
    circular: true,
    dependencyTypesNot: ["type-only"],
    viaOnly: { dependencyTypesNot: ["type-only"] },
  },
};

module.exports = {
  forbidden: [
    ...closedWorkspaceRules,
    ...paintBackendRules,
    ...documentModelRules,
    noProductionTestSupportRule,
    noProductionReferenceEditorRule,
    noRetiredRevisionResolverRule,
    useDedicatedReviewReadersRule,
    noCircularRuntimeImportsRule,
  ],
  options: {
    combinedDependencies: true,
    doNotFollow: {
      path: "node_modules",
      dependencyTypes: [
        "npm",
        "npm-dev",
        "npm-optional",
        "npm-peer",
        "npm-bundled",
        "npm-no-pkg",
      ],
    },
    exclude: {
      path: [
        "^packages/[^/]+/dist/",
        // Exclusion removes dependency edges too. Keep framework targets visible
        // to the docx-core boundary, including nested package-manager layouts.
        "(^|/)node_modules/(?!prosemirror-|.*/prosemirror-)",
        "^packages/docx-core/src/generated/",
        "^packages/core/src/generated/",
      ],
    },
    enhancedResolveOptions: {
      extensions: [
        ".ts",
        ".tsx",
        ".mts",
        ".cts",
        ".js",
        ".jsx",
        ".mjs",
        ".cjs",
        ".vue",
      ],
    },
    parser: "tsc",
    skipAnalysisNotInRules: true,
    tsConfig: {
      fileName: "tsconfig.depcruise.json",
    },
    tsPreCompilationDeps: true,
  },
};
