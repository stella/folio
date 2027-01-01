import {
  bunRules,
  bunTestRules,
  library,
  type LibraryOptions,
  libraryRules,
} from "@stll/oxlint-config";

import { baselineRules } from "./scripts/lib/lint-baseline";
import uiStyleOxlintBaseline from "./scripts/ui-style-oxlint-baseline.json" with { type: "json" };

// Vue composables use hook-like names but follow Vue's lifecycle, not React's.
// The package census in scripts/react-lint-scope.test.ts keeps this scope exact.
export const nonReactPackageOverride = {
  files: [
    "packages/agents/**",
    "packages/cli/**",
    "packages/core/**",
    "packages/docx-core/**",
    "packages/fonts/**",
    "packages/utf8-boundaries/**",
    "packages/nuxt/**",
    "packages/playground-vue/**",
    "packages/vue/**",
  ],
  rules: {
    ...Object.fromEntries(
      Object.keys(libraryRules)
        .filter((rule) => /^(?:react|react-hooks|react-compiler)\//u.test(rule))
        .map((rule) => [rule, "off" as const]),
    ),
    // This additional React rule is configured in the adapter override below.
    "react/jsx-no-constructed-context-values": "off" as const,
  },
};

// Bun selects the Oxlint parser by the exact filename oxlint.config.ts.
// Keep all profiles here so root-relative overrides apply to fixtures too.
const profile = process.env["FOLIO_LINT_PROFILE"];
const baselineOverrides = (): NonNullable<LibraryOptions["overrides"]> => {
  const uiStyleOverrides: NonNullable<LibraryOptions["overrides"]> = [
    {
      files: ["packages/*/src/**/*.{ts,tsx}"],
      rules: {
        "no-raw-backdrop-filter/no-raw-backdrop-filter": "error",
        "no-raw-shadow/no-raw-shadow": [
          "error",
          {
            ownerFiles: [
              {
                path: "packages/core/src/layout-painter/renderParagraph.ts",
                reason:
                  "Paints DOCX inline underline inside the document layout painter via inset box-shadow, not application UI.",
              },
            ],
          },
        ],
        "text-scale/text-scale": "error",
        "no-raw-easing/no-raw-easing": "error",
        "no-adhoc-loader/no-adhoc-loader": "error",
        "no-thinned-neutral/no-thinned-neutral": "error",
      },
    },
    {
      files: [
        "packages/*/src/**/*.test.{ts,tsx}",
        "packages/*/src/**/*.property.test.{ts,tsx}",
        "packages/*/src/**/__tests__/**/*.{ts,tsx}",
        "packages/*/src/**/__fixtures__/**/*.{ts,tsx}",
      ],
      rules: {
        "no-raw-backdrop-filter/no-raw-backdrop-filter": "off",
        "no-raw-shadow/no-raw-shadow": "off",
        "text-scale/text-scale": "off",
        "no-raw-easing/no-raw-easing": "off",
        "no-adhoc-loader/no-adhoc-loader": "off",
        "no-thinned-neutral/no-thinned-neutral": "off",
      },
    },
  ];
  if (profile !== "ui-styles") {
    const byRule = new Map<string, string[]>();
    for (const row of uiStyleOxlintBaseline) {
      const files = byRule.get(row.rule) ?? [];
      files.push(row.file);
      byRule.set(row.rule, files);
    }
    for (const [rule, files] of byRule) {
      uiStyleOverrides.push({ files, rules: { [rule]: "off" } });
    }
  }
  if (profile !== "identity-attributes" && profile !== "reserved-values")
    return uiStyleOverrides;
  const rule = baselineRules[profile];
  return [
    ...uiStyleOverrides,
    { files: ["packages/*/src/**/*.{ts,tsx}"], rules: { [rule]: "error" } },
    {
      files: [
        "packages/*/src/**/*.test.{ts,tsx}",
        "packages/*/src/**/*.property.test.{ts,tsx}",
        "packages/*/src/**/__tests__/**/*.{ts,tsx}",
        "packages/*/src/**/__fixtures__/**/*.{ts,tsx}",
      ],
      rules: { [rule]: "off" },
    },
  ];
};

// Standalone Bun lint config for @stll/folio.
//
// `library()` (from @stll/oxlint-config) is the shared base for publishable
// @stll library packages: it wires the stella-lowercase + no-raw-colors
// plugins, type-aware linting, denyWarnings, and the strict library rule set.
// On top of it we register folio's render-pipeline layer-boundary plugin and
// the matching per-directory overrides (paths are relative to the repo root,
// where `bun run lint` runs).

export default library({
  react: {
    files: [
      "packages/react/**/*.{ts,tsx}",
      "packages/editor-web/**/*.{ts,tsx}",
      "packages/playground/**/*.{ts,tsx}",
    ],
  },
  options: {
    // Folio's source carries `eslint-disable` / `oxlint-disable` directives
    // calibrated for the full monorepo ruleset (ultracite's core + react
    // presets plus ~40 custom stella plugins). This standalone config uses the
    // curated `library()` rule set, a strict subset, so some of those
    // directives suppress rules that are not registered here and would be
    // reported as "unused". Keep the directives intact (they document intent
    // and stay aligned with upstream) rather than mass-editing source, and turn
    // off the unused-directive check, which is not coherent against the subset.
    reportUnusedDisableDirectives: "off",
    // Tests have separate tsconfig.test.json files with Bun globals. The
    // typed pass targets package source, while bun check covers the test
    // projects and the syntax pass covers every lint root.
    typeAware: false,
  },
  rules: {
    "folio-editor-commands/command-owner-boundary": "error",
    "folio-editor-commands/run-formatting-lock-boundary": "error",
    "folio-editor-commands/node-markup-owner": "error",
    "folio-editor-commands/document-edit-owner": "error",
    "folio-shared-id-space/no-process-mint": "error",
    "folio-canonical-load/evaluation-owner": "error",
    "folio-deletion-marks/preserve-pending-deletions": "error",
    "folio-batch-boundaries/batches-fold-in-turn": "error",
    "folio-held-block-ids/reread-after-resolution": "error",
    // The fork permits non-null assertions and reassignment of locals.
    "typescript/no-non-null-assertion": "off",
    "no-useless-assignment": "off",
    // Correctness rules the shared preset enables; folio's source still has
    // findings for both.
    "unicorn/no-useless-spread": "off",
    "unicorn/prefer-string-starts-ends-with": "off",
    // `import type {} from` loads a module's `declare global` without
    // running it; tests and fixtures use it on purpose.
    "import/no-empty-named-blocks": "off",
    // ZIP archives are read and written by @stll/docx-core/zip, which bounds
    // every read and passes unchanged entries through; XML is read by
    // @stll/docx-core/xml, one bounded reader with a stated conformance.
    "no-restricted-imports": [
      "error",
      {
        paths: [
          {
            name: "jszip",
            message: "Use ZipArchive from @stll/docx-core/zip.",
          },
          {
            name: "client-zip",
            message: "Use createZipStream from @stll/docx-core/zip/stream.",
          },
          {
            name: "fast-xml-parser",
            message:
              "Read XML with readXml or wellFormedXmlIssue from @stll/docx-core/xml.",
          },
          {
            name: "@nodable/entities",
            message:
              "References are decoded by the reader in @stll/docx-core/xml.",
          },
        ],
      },
    ],
  },
  jsPlugins: [
    "./packages/utf8-boundaries/src/oxlint.ts",
    "./.oxlint-plugins/folio-clean-room-install.ts",
    "./.oxlint-plugins/folio-layer-boundaries.ts",
    "./.oxlint-plugins/folio-canonical-load.ts",
    "./.oxlint-plugins/folio-asset-urls.ts",
    "./.oxlint-plugins/folio-page-resources.ts",
    "./.oxlint-plugins/folio-base64.ts",
    "./.oxlint-plugins/folio-math-extremes.ts",
    "./.oxlint-plugins/folio-at-wraparound.ts",
    "./.oxlint-plugins/folio-item-at.ts",
    "./.oxlint-plugins/folio-read-model.ts",
    "./.oxlint-plugins/folio-editor-commands.ts",
    "./.oxlint-plugins/folio-shared-id-space.ts",
    "./.oxlint-plugins/folio-deletion-marks.ts",
    "./.oxlint-plugins/folio-batch-boundaries.ts",
    "./.oxlint-plugins/folio-held-block-ids.ts",
    "./.oxlint-plugins/folio-run-record.ts",
    "./.oxlint-plugins/folio-fragment-ownership.ts",
    "./.oxlint-plugins/folio-table-rows.ts",
    "./.oxlint-plugins/folio-find-navigation.ts",
    "./.oxlint-plugins/folio-control-reason.ts",
    "./.oxlint-plugins/folio-identity-attributes.ts",
    "./.oxlint-plugins/folio-painted-text.ts",
    "./.oxlint-plugins/folio-image-classes.ts",
    "./.oxlint-plugins/folio-geometry-owners.ts",
    "./.oxlint-plugins/folio-verbatim-capture.ts",
    "./.oxlint-plugins/folio-save-package.ts",
    "./.oxlint-plugins/folio-grid-span.ts",
    "./.oxlint-plugins/folio-docx-read-policy.ts",
    "./.oxlint-plugins/folio-ref-mirrors.ts",
    "./.oxlint-plugins/no-untranslated-jsx-literal.ts",
    "./.oxlint-plugins/folio-model-types.ts",
    "./.oxlint-plugins/folio-reserved-values.ts",
    "./.oxlint-plugins/folio-container-children.ts",
    "./.oxlint-plugins/folio-union-dispatch.ts",
    "./.oxlint-plugins/folio-xml-escaping.ts",
    "./.oxlint-plugins/folio-xml-splice.ts",
    "./.oxlint-plugins/folio-relationship-ids.ts",
    "./.oxlint-plugins/folio-annotation-ids.ts",
    "./.oxlint-plugins/folio-typecheck-proofs.ts",
    "./.oxlint-plugins/folio-harness-workspaces.ts",
    "./.oxlint-plugins/folio-test-dom.ts",
    "./.oxlint-plugins/folio-painted-positions.ts",
    "./.oxlint-plugins/folio-subprocess-bounds.ts",
    "./.oxlint-plugins/folio-async-properties.ts",
    "./.oxlint-plugins/folio-story-paragraphs.ts",
    "./.oxlint-plugins/folio-replay-oracle.ts",
    "./scripts/oxlint-presets/no-raw-backdrop-filter-plugin.mjs",
    "./scripts/oxlint-presets/no-raw-shadow-plugin.mjs",
    "./scripts/oxlint-presets/text-scale-plugin.mjs",
    "./scripts/oxlint-presets/no-raw-easing-plugin.mjs",
    "./scripts/oxlint-presets/no-adhoc-loader-plugin.mjs",
    "./scripts/oxlint-presets/no-thinned-neutral-plugin.mjs",
  ],
  ignorePatterns: [
    // Module-augmentation files must use `interface` for declaration merging;
    // bun lint --fix would rewrite it to `type` and break the augmentation.
    "packages/react/types/**/*.d.ts",
    // Machine-generated typed-message catalog (scripts/i18n-typegen.ts). Its
    // shape mirrors en.json byte-for-byte so `i18n-typegen --check` can diff it;
    // linting/`--fix` would rewrite it and break that drift check.
    "**/*.gen.ts",
    // wasm-bindgen output is verified byte-for-byte by wasm:check. Formatting
    // or lint fixes would make the committed artifact differ from its source.
    "packages/docx-core/src/generated/**",
    "packages/core/src/generated/**",
    // Lint-rule fixtures contain deliberate violations; the repo-wide run must
    // skip them. scripts/no-untranslated-jsx-literal.test.ts lints them
    // explicitly with the fixtures profile to assert the rule's behaviour.
    ...(profile === "fixtures" ? [] : ["test/__fixtures__/**"]),
  ],
  overrides: [
    { files: ["**/*"], rules: bunRules },
    {
      // The .spec.ts suites use Playwright and .tear.ts uses Tear.
      files: ["**/*.test.{ts,tsx,js,jsx,mts,cts,mjs,cjs}"],
      rules: bunTestRules,
    },
    {
      // Boundary fixtures model CommonJS imports with `require` in TypeScript.
      files: ["test/__fixtures__/**"],
      rules: { "typescript/no-require-imports": "off" },
    },
    {
      files: [
        "packages/react/src/paged-editor/ImageSelectionOverlay.tsx",
        "packages/vue/src/components/ImageSelectionOverlay.vue",
        "test/__fixtures__/geometry-owner/**",
      ],
      rules: {
        "folio-geometry-owners/image-resize-owner": "error",
      },
    },
    {
      files: [
        "packages/core/src/display-list/build/glyphs.ts",
        "packages/core/src/layout-bridge/engine/clickToPosition.ts",
        "packages/core/src/layout-bridge/engine/selectionRects.ts",
        "test/__fixtures__/positioned-advance.*.ts",
      ],
      rules: { "folio-painted-text/positioned-advance-owner": "error" },
    },
    {
      // Hosts and adapters hit-test images by these classes; the registry is
      // the one spelling of them.
      files: [
        "packages/*/src/**/*.{ts,tsx,js,jsx,vue}",
        "test/__fixtures__/image-classes.*.ts",
      ],
      rules: { "folio-image-classes/image-class-owner": "error" },
    },
    {
      files: ["packages/core/src/render-dom/imageClassNames.ts"],
      rules: { "folio-image-classes/image-class-owner": "off" },
    },
    {
      files: ["packages/*/src/**/*.{ts,tsx,js,jsx,vue}"],
      rules: {
        "utf8-boundaries/no-chunked-text-codec": "error",
      },
    },
    {
      files: ["**/*.test.*", "**/__tests__/**", "**/generated/**"],
      rules: {
        "utf8-boundaries/no-chunked-text-codec": "off",
      },
    },
    {
      // A painted element's editor positions are stored by
      // packages/core/src/utils/paintedPositions.ts alone. The fixtures verify
      // the rule.
      files: [
        "packages/*/src/**/*.{ts,tsx,js,jsx,vue}",
        "test/__fixtures__/painted-positions.*.ts",
      ],
      rules: {
        "folio-painted-positions/position-attribute-owner": "error",
      },
    },
    {
      // Tests and the playgrounds' test bridges assert or locate what was
      // painted, as a consumer reading the page would.
      files: [
        "packages/*/src/**/*.test.*",
        "packages/*/src/**/__tests__/**",
        "packages/playground/**",
        "packages/playground-vue/**",
      ],
      rules: {
        "folio-painted-positions/position-attribute-owner": "off",
      },
    },
    {
      // Canonical session code reads a story's paragraphs together with those
      // of its text boxes, which the session names through the story. The
      // fixtures verify the rule.
      files: [
        "packages/core/src/canonical/**/*.ts",
        "packages/core/src/**/canonical*.ts",
        "test/__fixtures__/story-paragraphs.*.ts",
      ],
      rules: { "folio-story-paragraphs/through-text-boxes": "error" },
    },
    {
      // The zip module of `@stll/docx-core` owns the archive policy every
      // package read applies. The fixtures verify the rule.
      files: [
        "packages/core/src/**/*.ts",
        "packages/cli/src/**/*.ts",
        "packages/docx-core/src/**/*.ts",
        "test/__fixtures__/docx-read-policy.*.ts",
      ],
      rules: { "folio-docx-read-policy/read-under-policy": "error" },
    },
    {
      // The policy's own readers, and tests and their fixtures, which build
      // and inspect packages they wrote.
      files: [
        "packages/docx-core/src/zip/**",
        "packages/core/src/**/*.test.*",
        "packages/core/src/**/__tests__/**",
        "packages/core/src/**/fixtures/**",
        "packages/cli/src/**/*.test.*",
        "packages/cli/src/**/__tests__/**",
        "packages/docx-core/src/**/*.test.*",
        "packages/docx-core/src/**/__tests__/**",
      ],
      rules: { "folio-docx-read-policy/read-under-policy": "off" },
    },
    {
      // Tests state the story structure they build.
      files: [
        "packages/core/src/**/*.test.*",
        "packages/core/src/**/__tests__/**",
      ],
      rules: { "folio-story-paragraphs/through-text-boxes": "off" },
    },
    {
      files: [
        "scripts/**/*.{ts,js,mts,mjs,cts,cjs}",
        "test/__fixtures__/clean-room-install.*.ts",
      ],
      rules: { "folio-clean-room-install/install-owner": "error" },
    },
    {
      // Custom oxlint plugin sources traverse AST nodes the runtime delivers
      // as untyped (effectively `any`); strict any-flow rules add noise here.
      files: [".oxlint-plugins/**/*.{ts,tsx}"],
      rules: {
        "typescript/no-unsafe-assignment": "off",
        "typescript/no-unsafe-member-access": "off",
        "typescript/no-unsafe-call": "off",
        "typescript/no-unsafe-return": "off",
        "typescript/no-unsafe-argument": "off",
        "typescript/strict-boolean-expressions": "off",
        "require-unicode-regexp": "off",
        "no-nested-ternary": "off",
      },
    },
    {
      // Build/profiling/validation scripts: operational glue that prints to the
      // terminal and consumes untyped dynamic data. Covers the shared root
      // scripts (prepare-publish, validate-dist) and each package's own scripts.
      files: ["scripts/**/*.{ts,tsx}", "packages/*/scripts/**/*.{ts,tsx}"],
      rules: {
        "no-console": "off",
        "typescript/no-unsafe-assignment": "off",
        "typescript/no-unsafe-member-access": "off",
        "typescript/no-unsafe-call": "off",
        "typescript/no-unsafe-return": "off",
        "typescript/no-unsafe-argument": "off",
        "typescript/strict-boolean-expressions": "off",
        "typescript/no-redundant-type-constituents": "off",
      },
    },
    {
      files: [
        "packages/core/src/layout-bridge/dom/clickToPositionDom.ts",
        "packages/core/src/layout-bridge/headerFooterLayout.ts",
        "packages/core/src/paged-layout/rangeProjection.ts",
        "packages/core/src/prosemirror/utils/visualLineNavigation.ts",
        "packages/core/src/render-dom/HeaderFooterSelectionOverlay.ts",
        "packages/core/src/render-dom/RenderedDomContext.ts",
        "packages/react/src/paged-editor/PagedEditor.tsx",
        "packages/react/src/paged-editor/useVisualLineNavigation.ts",
        "test/__fixtures__/painted-text.*.ts",
      ],
      rules: {
        "folio-painted-text/no-direct-text-shape": "error",
      },
    },
    {
      // The paginator owns page-fragment commits because insertion may consume
      // a pending section transition. The fixtures verify this custom rule;
      // repo-wide lint ignores their deliberate violation.
      files: [
        "packages/core/src/layout-engine/**/*.{ts,tsx}",
        "test/__fixtures__/fragment-ownership.*.ts",
      ],
      rules: {
        "folio-fragment-ownership/no-direct-page-fragment-push": "error",
      },
    },
    {
      // Pagination sizes a continuation's opening row once and fragment
      // readers take it, with the row above, from the fragment. The fixtures
      // verify this custom rule; repo-wide lint ignores their violations.
      files: [
        "packages/core/src/**/*.{ts,tsx}",
        "test/__fixtures__/table-row-owners.*.ts",
      ],
      rules: {
        "folio-table-rows/row-height-owners": "error",
      },
    },
    {
      // `docx/verbatimCapture` owns the conversion a Strict fragment needs
      // before a Transitional part replays it. The fixtures verify this custom
      // rule; repo-wide lint ignores their deliberate violation.
      files: [
        "packages/core/src/docx/**/*.ts",
        "test/__fixtures__/verbatim-capture.*.ts",
      ],
      rules: {
        "folio-verbatim-capture/no-direct-element-to-xml": "error",
      },
    },
    {
      // `model/tableGridLimits` owns how many columns a cell's span covers.
      // The fixtures verify this custom rule; repo-wide lint ignores their
      // deliberate violation.
      files: [
        "packages/*/src/**/*.{ts,tsx}",
        "scripts/**/*.ts",
        "test/**/*.ts",
      ],
      rules: {
        "folio-grid-span/read-through-owner": "error",
      },
    },
    {
      // `docx/mainDocumentPart` owns where the main document sits in a package
      // a save writes over. The fixtures verify this custom rule; repo-wide
      // lint ignores their deliberate violation.
      files: [
        "packages/core/src/docx/rezip.ts",
        "packages/core/src/docx/selectiveSave.ts",
        "packages/core/src/docx/canonicalSave.ts",
        "packages/core/src/docx/canonicalStoryRepack.ts",
        "test/__fixtures__/save-package.*.ts",
      ],
      rules: {
        "folio-save-package/read-through-owner": "error",
      },
    },
    {
      // Every source-backed run rebuilt from editor marks restores its source
      // run record. Fresh run builders without source marks need no restoration.
      files: [
        "packages/core/src/prosemirror/conversion/fromProseDoc.ts",
        "test/__fixtures__/run-record-metadata.*.ts",
      ],
      rules: {
        "folio-run-record/restore-source-run-record": "error",
      },
    },
    {
      // One way to walk a container's children. The shrink-only baseline holds
      // the parsers that predate the dispatcher at their current count.
      // The fixtures verify this custom rule; repo-wide lint ignores their
      // deliberate violation.
      files: [
        "packages/core/src/docx/**/*.ts",
        "test/__fixtures__/container-children.*.ts",
      ],
      rules: {
        "folio-container-children/no-hand-rolled-child-dispatch": "error",
      },
    },
    {
      // A child-dispatch table is built once per module, not once per element
      // walked. See `.oxlint-plugins/folio-container-children.ts`; the
      // fixtures verify the rule and repo-wide lint ignores them.
      files: [
        "packages/*/src/**/*.ts",
        "test/__fixtures__/dispatch-handler-tables.*.ts",
      ],
      rules: {
        "folio-container-children/module-level-handler-tables": "error",
      },
    },
    {
      // A test asserts on a name it already knows; it parses no package.
      files: ["packages/core/src/docx/**/*.test.ts"],
      rules: {
        "folio-container-children/no-hand-rolled-child-dispatch": "off",
      },
    },
    {
      // A test walks a handful of elements; its table's cost is not the parser's.
      files: ["packages/**/*.test.ts"],
      rules: {
        "folio-container-children/module-level-handler-tables": "off",
      },
    },
    {
      // A test may serialize markup directly; it writes no package part.
      files: ["packages/core/src/docx/**/*.test.ts"],
      rules: {
        "folio-verbatim-capture/no-direct-element-to-xml": "off",
      },
    },
    {
      // `docx-core/serialize/xmlEscape` owns XML escaping. These directories
      // write the parts of a `.docx`, so a second escaper here decides whether
      // Word opens the package; the owner's own file is exempt inside the rule.
      // The fixtures verify this custom rule; repo-wide lint ignores their
      // deliberate violation.
      files: [
        "packages/core/src/docx/**/*.ts",
        "packages/core/src/internal/**/*.ts",
        "packages/docx-core/src/**/*.ts",
        "test/__fixtures__/xml-escaping.*.ts",
      ],
      rules: {
        "folio-xml-escaping/no-hand-rolled-xml-escape": "error",
      },
    },
    {
      // A model content union grows, and a chain of `else if` over its tag
      // absorbs the new member silently. These directories dispatch on those
      // unions and have been converted to `switch` plus a `never` default; the
      // glob may grow as the rest follow it, and may not shrink. The fixtures
      // verify this custom rule; repo-wide lint ignores their deliberate
      // violation.
      files: [
        "packages/core/src/prosemirror/conversion/**/*.ts",
        "packages/core/src/docx/serializer/**/*.ts",
        "packages/core/src/markdown/**/*.ts",
        "packages/docx-core/src/serialize/**/*.ts",
        "test/__fixtures__/union-dispatch.*.ts",
      ],
      rules: {
        "folio-union-dispatch/exhaustive-model-union-dispatch": "error",
      },
    },
    {
      // A test narrows a union to reach the value it asserts on; it projects
      // nothing, and a member it does not name fails the assertion below.
      files: [
        "packages/core/src/prosemirror/conversion/**/*.test.ts",
        "packages/core/src/docx/serializer/**/*.test.ts",
        "packages/core/src/markdown/**/*.test.ts",
        "packages/docx-core/src/serialize/**/*.test.ts",
      ],
      rules: {
        "folio-union-dispatch/exhaustive-model-union-dispatch": "off",
      },
    },
    {
      // A relationship reference has one spelling for absence. `Image.rId` is
      // a branded id, so the compiler holds that field; the references still
      // typed as plain strings are held here. The fixtures verify this custom
      // rule; repo-wide lint ignores their deliberate violation.
      files: [
        "packages/*/src/**/*.{ts,tsx}",
        "test/__fixtures__/relationship-ids.*.ts",
      ],
      rules: {
        "folio-relationship-ids/no-empty-relationship-id": "error",
      },
    },
    {
      // An annotation id is a `w:id`, and `0` is the first real one, so absence
      // is tested against `undefined` or `null`, never by truthiness. The fixtures
      // verify this custom rule; repo-wide lint ignores their deliberate
      // violation.
      files: [
        "packages/*/src/**/*.{ts,tsx}",
        "test/__fixtures__/annotation-ids.*.ts",
      ],
      rules: {
        "folio-annotation-ids/no-annotation-id-truthiness": "error",
      },
    },
    {
      // Folio render-pipeline layer boundaries. The painter is downstream of
      // the engine and bridge and must not import upstream concerns; the bridge
      // and engine must not pull from the painter. See
      // `.oxlint-plugins/folio-layer-boundaries.ts` and the matching test at
      // `src/core/__tests__/layer-boundaries.test.ts`.
      files: [
        "packages/core/src/layout-bridge/**/*.{ts,tsx}",
        "packages/core/src/layout-engine/**/*.{ts,tsx}",
        "packages/core/src/layout-painter/**/*.{ts,tsx}",
      ],
      rules: {
        "folio-layer-boundaries/no-upstream-import": "error",
      },
    },
    {
      files: [
        "packages/core/src/layout-painter/**/*.{ts,tsx}",
        "packages/react/src/paged-editor/PagedEditor.tsx",
        "packages/vue/src/composables/useDocxEditor.ts",
        "test/__fixtures__/page-resources.*.ts",
      ],
      rules: {
        "folio-page-resources/release-before-page-removal": "error",
      },
    },
    {
      // Worker/asset URL targets must survive the package build. A
      // `new URL("<x>.ts", import.meta.url)` in shipped source resolves to a
      // file the dist build never emits (it renames `.ts` -> `.js`), aborting a
      // downstream bundler with UNRESOLVED_ENTRY. See
      // `.oxlint-plugins/folio-asset-urls.ts` and the matching test at
      // `packages/core/src/__tests__/asset-url-extensions.test.ts`.
      files: ["packages/*/src/**/*.{ts,tsx}"],
      rules: {
        "folio-asset-urls/no-source-extension-url": "error",
      },
    },
    {
      // `utils/base64` owns bytes-to-base64 for the package. `btoa` needs a
      // binary string, and the usual ways of building one are either wrong in
      // browsers (`TextDecoder("latin1")` is windows-1252) or allocate a copy
      // of the input. See `.oxlint-plugins/folio-base64.ts` and the matching
      // test at `scripts/base64-owner-lint.test.ts`, which lints the
      // `test/__fixtures__` files covered here.
      files: [
        "packages/*/src/**/*.{ts,tsx}",
        "test/__fixtures__/base64-owner.*.ts",
      ],
      rules: {
        "folio-base64/no-hand-rolled-base64": "error",
      },
    },
    {
      // A spread into `Math.max` / `Math.min` throws `RangeError` once the
      // array outgrows the engine's argument limit; package source folds
      // through its `maxOf` / `minOf` helper instead. Tests choose their input
      // sizes. See `.oxlint-plugins/folio-math-extremes.ts` and the matching
      // test at `scripts/math-extremes-lint.test.ts`, which lints the
      // `test/__fixtures__` files covered here.
      files: [
        "packages/*/src/**/*.{ts,tsx,js,jsx,vue}",
        "test/__fixtures__/math-extremes.*.ts",
      ],
      rules: {
        "folio-math-extremes/no-spread-arguments": "error",
      },
    },
    {
      files: ["packages/*/src/**/*.test.*", "packages/*/src/**/__tests__/**"],
      rules: {
        "folio-math-extremes/no-spread-arguments": "off",
      },
    },
    {
      // `.at()` counts a negative index from the end, so `list.at(index - 1)`
      // at the list's start reads its last item; package source reads
      // the item before an index through its `itemBefore` helper. Tests
      // choose their indexes. See `.oxlint-plugins/folio-at-wraparound.ts` and
      // the matching test at `scripts/at-wraparound-lint.test.ts`, which lints
      // the `test/__fixtures__` files covered here.
      files: [
        "packages/*/src/**/*.{ts,tsx,js,jsx,vue}",
        "test/__fixtures__/at-wraparound.*.ts",
      ],
      rules: {
        "folio-at-wraparound/no-computed-negative-index": "error",
      },
    },
    {
      files: ["packages/*/src/**/*.test.*", "packages/*/src/**/__tests__/**"],
      rules: {
        "folio-at-wraparound/no-computed-negative-index": "off",
      },
    },
    {
      // A test reads an item it expects with `itemAt(list, index)` from
      // `test/itemAt.ts`, not `list.at(index) ?? panic(...)`. See
      // `.oxlint-plugins/folio-item-at.ts`, its codemod
      // `scripts/codemod-item-at.ts`, and `scripts/item-at-lint.test.ts`,
      // which lints the `test/__fixtures__` files covered here.
      files: [
        "packages/*/src/**/*.test.*",
        "packages/*/src/**/__tests__/**",
        "packages/*/test/**",
        "scripts/**/*.test.*",
        "test/**",
        "tests/**",
      ],
      rules: {
        "folio-item-at/no-inline-item-at": "error",
      },
    },
    {
      // The consumer scenarios are copied out as their own package, so they
      // cannot import `test/itemAt.ts`; they read items with `node:assert`.
      files: ["test/consumer-scenarios/**"],
      rules: {
        "folio-item-at/no-inline-item-at": "off",
      },
    },
    {
      // A host holds its document model as `ReadonlyDocument`, shared with the
      // session, its caches and the undo history. `readModel` is the one
      // place it is read as a plain `Document`, for readers a deep-freeze test
      // covers; a writer copies the model first. Any other cast to the model
      // `Document` hides a writer from the compiler. See
      // `.oxlint-plugins/folio-read-model.ts` and the matching test at
      // `scripts/read-model-lint.test.ts`, which lints the `test/__fixtures__`
      // files covered here.
      files: [
        "packages/*/src/**/*.{ts,tsx,vue}",
        "test/__fixtures__/read-model-cast.*.{ts,vue}",
        "test/__fixtures__/read-model-attr-cast.*.ts",
      ],
      rules: {
        "folio-read-model/no-model-document-cast": "error",
        "folio-read-model/no-read-only-attr-cast": "error",
      },
    },
    {
      // The owner itself, and tests, which cast fixture literals they build
      // rather than a model they were handed.
      files: [
        "packages/core/src/types/documentModel.ts",
        "packages/*/src/**/*.test.{ts,tsx}",
        "packages/*/src/**/__tests__/**",
      ],
      rules: {
        "folio-read-model/no-model-document-cast": "off",
        "folio-read-model/no-read-only-attr-cast": "off",
      },
    },
    {
      // `spliceXml` owns cutting a region out of a serialized DOCX part. A part
      // carries range markers in halves (comment, bookmark, tracked move), and
      // a patch that keeps the rest of the part byte-for-byte can delete one
      // half and leave the other standing; the owner refuses such a result. See
      // `.oxlint-plugins/folio-xml-splice.ts` and the matching test at
      // `scripts/xml-splice-owner-lint.test.ts`, which lints the
      // `test/__fixtures__` files covered here. Scoped to the layer that
      // patches serialized parts: slicing display text elsewhere risks no
      // marker, and a test assembles expected markup rather than patching a
      // package.
      files: [
        "packages/core/src/docx/**/*.ts",
        "test/__fixtures__/xml-splice-owner.*.ts",
      ],
      excludeFiles: ["packages/core/src/docx/**/*.test.ts"],
      rules: {
        "folio-xml-splice/no-hand-rolled-splice": [
          "error",
          {
            allowedFunctions: [
              // The owner: it applies the offsets and then refuses a result
              // that would leave a range with one half.
              "spliceXml",
              // Operates on one tag's attribute list, dropping a stale
              // attribute the writer is about to re-emit. A range marker is
              // an element, so nothing inside an attribute list can be half
              // of one.
              "withoutAttr",
            ],
          },
        ],
      },
    },
    {
      // Every user-facing string in the React editor must go through
      // use-intl (`useTranslations`) so it exists in the locale catalogs;
      // a raw JSX text literal ships English verbatim to all 18 locales.
      // See `.oxlint-plugins/no-untranslated-jsx-literal.ts` and the
      // matching test at `scripts/no-untranslated-jsx-literal.test.ts`,
      // which lints the `test/__fixtures__` files covered here.
      files: ["packages/react/src/**/*.tsx", "test/__fixtures__/**/*.tsx"],
      rules: {
        "no-untranslated-jsx-literal/no-untranslated-jsx-literal": [
          "error",
          {
            // "stella" is the product brand mark (e.g. the autocomplete caret
            // badge); like i18n-check's ALLOWED_IDENTICAL list, it reads the
            // same in every locale and never belongs in the catalogs.
            allowedText: ["stella"],
          },
        ],
      },
    },
    {
      // Folio core is the headless, framework-neutral core. Forbid React,
      // react-dom, and @stll/ui (type-only imports included) anywhere under
      // core/, so adapters can all sit on one shared core. See the matching
      // test at `src/core/__tests__/react-free-core.test.ts`.
      files: [
        "packages/core/src/**/*.{ts,tsx}",
        "test/__fixtures__/packages/core/src/**/*.{ts,tsx}",
      ],
      rules: {
        "folio-layer-boundaries/controller-and-engine-seams": "error",
        "folio-layer-boundaries/no-react-in-core": "error",
      },
    },
    {
      // A paint backend consumes the display list and nothing else. The coarse
      // half of that boundary (no edge to the layout engine at all) is a
      // dependency-cruiser rule; this one checks the shape of the remaining
      // edge, which dependency-cruiser cannot see: the display-list types must
      // arrive as types, so that data crosses the seam and behaviour does not.
      files: [
        "packages/core/src/pdf/**/*.ts",
        "packages/core/src/display-list/dom/**/*.ts",
      ],
      rules: {
        "folio-layer-boundaries/paint-backend-seam": "error",
      },
    },
    {
      // Each artifact compiled from Rust has one boundary module around it: the
      // DOCX kernel behind docx-core's projection, the text shaper behind
      // core's. Prevent a TypeScript reimplementation of what the crate does,
      // or a second entry point to the artifact, from appearing silently.
      files: [
        "packages/docx-core/src/**/*.{ts,tsx}",
        "packages/core/src/**/*.{ts,tsx}",
        "test/__fixtures__/packages/docx-core/src/**/*.{ts,tsx}",
        "test/__fixtures__/packages/core/src/**/*.{ts,tsx}",
      ],
      rules: {
        "folio-layer-boundaries/rust-projection-boundary": "error",
      },
    },
    {
      // Render-storm guards for the React package. folio-react ships WITHOUT
      // the React Compiler (the Bun build has no compiler pass, and
      // consumers import the prebuilt dist), so referential identity is
      // load-bearing: manual memoization is what keeps the editor's render
      // pipeline cheap, and an inline value passed as a context `value` (or to
      // a memoized child) silently defeats every bailout downstream. Consumers
      // that run the React Compiler over their own app code do not need these
      // rules; they are scoped to this package's source only.
      //
      files: ["packages/react/src/**/*.{ts,tsx}"],
      plugins: ["react", "react-perf"],
      rules: {
        "react/jsx-no-constructed-context-values": "error",
        // Intrinsic elements do not have React memoization boundaries, so a
        // fresh DOM prop cannot invalidate a child-component bailout. Keep the
        // rules strict at every component boundary without forcing no-op
        // memoization around native event handlers and style objects.
        "react-perf/jsx-no-jsx-as-prop": ["error", { nativeAllowList: "all" }],
        "react-perf/jsx-no-new-array-as-prop": [
          "error",
          { nativeAllowList: "all" },
        ],
        "react-perf/jsx-no-new-function-as-prop": [
          "error",
          { nativeAllowList: "all" },
        ],
        "react-perf/jsx-no-new-object-as-prop": [
          "error",
          { nativeAllowList: "all" },
        ],
      },
    },
    {
      // A ref reassigned from render scope mirrors state; an imperative write
      // elsewhere is overwritten by the next render and defeats identity
      // checks against the ref. See `.oxlint-plugins/folio-ref-mirrors.ts`
      // and the matching test at `scripts/ref-mirror-lint.test.ts`.
      files: [
        "packages/react/src/**/*.{ts,tsx}",
        "test/__fixtures__/ref-mirror.*.ts",
      ],
      rules: {
        "folio-ref-mirrors/no-write-to-render-mirrored-ref": "error",
      },
    },
    {
      // Folio model seam. The model type layer is pure data: forbid it from
      // importing ProseMirror, DOM render, React, @stll/ui, or engine behavior.
      // See the matching test at `src/core/__tests__/model-purity.test.ts`.
      files: [
        "packages/core/src/types/**/*.ts",
        "packages/core/src/layout-engine/types.ts",
        "packages/core/src/layout-engine/measure/measureTypes.ts",
      ],
      rules: {
        "folio-layer-boundaries/model-is-pure-data": "error",
      },
    },
    {
      // A field attached to a shared model type through a local intersection,
      // or read back with an `in` check, is invisible to every other
      // projection of the model (issue #845). See
      // `.oxlint-plugins/folio-model-types.ts` and the matching test at
      // `scripts/model-types-lint.test.ts`.
      files: [
        "packages/*/src/**/*.{ts,tsx}",
        "test/__fixtures__/model-types.*.ts",
      ],
      rules: {
        "folio-model-types/no-model-intersection-widening": "error",
        "folio-model-types/no-in-check-on-model": "error",
      },
    },
    {
      // TypeScript compares `readonly` only on arrays, so a model record's
      // read-only form is refused where the writable record is expected only
      // when the record carries the `WritableRecord` mark. Every record a model
      // declaration spells carries it (the rule skips `deepReadonly.ts`, the
      // generated files and tests). See `.oxlint-plugins/folio-model-types.ts`
      // and the matching test at `scripts/model-types-lint.test.ts`.
      files: [
        "packages/docx-core/src/model/**/*.ts",
        "test/__fixtures__/writable-record-mark.*.ts",
      ],
      rules: {
        "folio-model-types/writable-record-mark": "error",
      },
    },
    {
      // An OOXML reserved value read a second time is how the sentinel gets
      // handled in one place and missed in the next. Over published source the
      // rule runs in the reserved-values profile against a shrink-only
      // baseline (`bun run check:reserved-values`), because the repository
      // predates the registry; here it covers only the fixtures its wiring test
      // lints. See `.oxlint-plugins/folio-reserved-values.ts` and the matching
      // test at `scripts/reserved-values-lint.test.ts`.
      files: ["test/__fixtures__/reserved-values.*.ts"],
      rules: {
        "folio-reserved-values/no-bare-reserved-compare": "error",
      },
    },
    {
      // Every package's `typecheck` runs over `tsconfig.build.json`, which
      // excludes `**/*.test.ts`, so a `@ts-expect-error` in a test file is read
      // by no compiler: the claim it makes can stop holding, and the directive
      // itself can go stale, with nothing to report either. Compile-time proofs
      // belong in `*.typecheck.ts`. See
      // `.oxlint-plugins/folio-typecheck-proofs.ts` and the matching test at
      // `scripts/typecheck-proofs-lint.test.ts`, which lints the
      // `test/__fixtures__` files covered here.
      files: [
        "**/*.test.ts",
        "**/*.test.tsx",
        "test/__fixtures__/typecheck-proofs.*.ts",
      ],
      rules: {
        "folio-typecheck-proofs/no-type-suppression-in-test": [
          "error",
          {
            // Empty, and meant to stay so: a test that needs a suppression is
            // a claim filed in the wrong place, and an exception is a reviewed
            // change here rather than a disable comment at the call site.
            allowedFiles: [],
          },
        ],
        "folio-typecheck-proofs/no-unchecked-field-gate": "error",
      },
    },
    {
      // An identity-bearing attribute resolved by prefix reads a foreign
      // attribute with the same local name as the real one. Over published
      // source the rule runs in the identity-attributes profile
      // against a shrink-only baseline (`bun run check:identity-attributes`),
      // because the repository predates the derived set; here it covers only
      // the fixtures its wiring test lints. See
      // `.oxlint-plugins/folio-identity-attributes.ts` and the matching test at
      // `scripts/identity-attributes-lint.test.ts`.
      files: ["test/__fixtures__/identity-attributes.*.ts"],
      rules: {
        "folio-identity-attributes/no-prefix-resolved-identity-read": "error",
      },
    },
    {
      // Root Playwright and parity harnesses run under Node, so runtime imports
      // must resolve from the root manifest. Fixtures exercise every module
      // syntax this guard handles; repo-wide lint ignores those fixtures.
      files: [
        "tests/visual/**/*.{ts,tsx}",
        "tests/parity/**/*.{ts,tsx}",
        "test/__fixtures__/harness-workspace*.ts",
      ],
      rules: {
        "folio-harness-workspaces/no-undeclared-workspace-runtime-import":
          "error",
      },
    },
    {
      // The batch contract's replay oracle shares no code with either engine.
      // See `.oxlint-plugins/folio-replay-oracle.ts` and
      // `scripts/replay-oracle-lint.test.ts`.
      files: [
        "test/consumer-scenarios/support/contract-replay.ts",
        "test/__fixtures__/replay-oracle.*.ts",
      ],
      rules: { "folio-replay-oracle/public-imports-only": "error" },
    },
    {
      files: [
        "packages/react/src/**/*.{ts,tsx}",
        "packages/vue/src/**/*.ts",
        "test/__fixtures__/find-navigation*/**/*.ts",
      ],
      rules: { "folio-find-navigation/navigation-owner": "error" },
    },
    {
      // A gated control carries its reason in `disabledReason` or a
      // `ControlReasonHint`, never in `title`. See
      // `.oxlint-plugins/folio-control-reason.ts` and the matching test at
      // `scripts/control-reason-lint.test.ts`.
      files: [
        "packages/react/src/**/*.tsx",
        "packages/playground/src/**/*.tsx",
        "test/__fixtures__/control-reason.*.tsx",
      ],
      rules: { "folio-control-reason/reason-not-in-title": "error" },
    },
    {
      files: [
        "packages/agents/src/**/*.ts",
        "test/__fixtures__/agent-core-imports.*.ts",
      ],
      rules: {
        "folio-layer-boundaries/agents-contract-import": "error",
      },
    },
    {
      files: [
        "packages/core/src/**/*.test.{ts,tsx}",
        "packages/vue/src/**/*.test.ts",
        "test/__fixtures__/test-dom*.ts",
      ],
      rules: { "folio-test-dom/dom-lease-owner": "error" },
    },
    {
      // A test that starts a child process runs it through `runChild` from
      // `test/subprocess.ts` and is bounded by `subprocessTestTimeout`, never
      // by a bare wall-clock limit, so a slow runner does not fail a child
      // that would have finished and a hung child is reported by its own
      // test. See `.oxlint-plugins/folio-subprocess-bounds.ts` and the
      // matching test at `scripts/subprocess-bounds-lint.test.ts`, which lints
      // the `test/__fixtures__` files covered here;
      // `scripts/source-guard-budgets.test.ts` checks that every test file is
      // covered.
      files: [
        "**/*.test.{ts,tsx,mts,mjs}",
        "test/__fixtures__/subprocess-bounds/*.ts",
      ],
      rules: {
        "folio-subprocess-bounds/bounded-child-tests": "error",
      },
    },
    {
      // Every property run is awaited: a dropped promise lets the test pass
      // before a counterexample is found. See
      // `.oxlint-plugins/folio-async-properties.ts` and
      // `scripts/async-properties-lint.test.ts`, which lints the
      // `test/__fixtures__` files covered here.
      files: ["**/*.{ts,tsx,mts}"],
      rules: {
        "folio-async-properties/awaited-runs": "error",
      },
    },
    ...baselineOverrides(),
    nonReactPackageOverride,
  ],
});
