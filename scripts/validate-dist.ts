#!/usr/bin/env bun
// Clean-room validation that the *published* shape of a folio package works.
//
// Usage: `bun scripts/validate-dist.ts <utf8-boundaries|fonts|docx-core|core|react|agents|cli|vue|nuxt>`
//
// For the named package it builds, transforms its package.json to the dist
// shape exactly like the publish workflow (`prepare-publish.ts`), packs a
// tarball with `bun pm pack` (which rewrites `workspace:` / `catalog:`
// protocols to concrete versions), then installs that tarball into a throwaway
// project OUTSIDE the monorepo and runs the package's checks against it.
//
// vue already ships dist-shaped exports in-repo, so the prepare-publish
// transform is skipped for it (it only understands core/react/agents's
// `./src/*.ts` string exports). Its type check runs under `bundler` resolution
// only — the resolution Vite/Nuxt consumers use — because vite-plugin-dts
// emits extensionless relative re-exports that a node16/nodenext consumer
// rejects (a pre-existing vue build gap).
//
//   docx-core — runtime, types, externals, packaged assets, and attribution.
//   utf8-boundaries — runtime, types, and externals for `.`, `./oxlint`, and `./testing`.
//   fonts — runtime and types for `.` and `./node`; every face `fonts.css`
//           declares and the catalogue lists is in the tarball, and the Node
//           reader returns real `.woff` bytes from the installed package.
//
//   core  — 4 checks:
//     1. Runtime  — ESM `import` of `.`, `/markdown`, `/server`, `/redline`, and a `./*`
//                   wildcard subpath loads with the expected exports.
//     2. Types    — a `.ts` consumer importing every surface typechecks under
//                   both `moduleResolution: node16` and `bundler`.
//     3. External — React is never bundled; prosemirror stays external.
//
//   react — 6 checks (the five below plus the messages subpath declaration):
//     1. Runtime  — ESM `import` of `@stll/folio-react` and
//                   `@stll/folio-react/messages` resolve, including its
//                   transitive `@stll/folio-core` imports (installed from a
//                   sibling tarball, npm-style). `getFolioMessages` returns a
//                   `{ folio }` catalog for a bundled and a fallback locale.
//     2. Types    — node16 + bundler.
//     3. CSS      — `dist/editor.css` exists, parses, carries the bundled rules,
//                   and preserves the `@stll/folio-fonts` `@import` (not
//                   inlined), which resolves in the clean room.
//     4. External — React / react-dom / React Compiler runtime / ProseMirror
//                   AND `@stll/folio-core` are imported as externals, never
//                   bundled into the JS. Requiring the compiler runtime import
//                   also proves the published JS passed through the compiler.
//     5. Messages — the published `messages.d.ts` exports `FolioMessages` /
//                   `getFolioMessages` and never imports a `./messages/*.json`
//                   source file (dist inlines the JSON, ships no JSON).
//
//   agents — 3 checks (no CSS, no messages subpath — a headless tool-schema
//   library over @stll/folio-core):
//     1. Runtime  — ESM `import` of `@stll/folio-agents` resolves, including
//                   its transitive `@stll/folio-core` import (installed from a
//                   sibling tarball, npm-style), and exposes
//                   `getFolioToolDefinitions`, `executeFolioToolCall`,
//                   `toAnthropicTools`, `toOpenAITools`, `createReviewerBridge`,
//                   `createEditorRefBridge`, and `FOLIO_AGENT_TOOLS`.
//     2. Types    — node16 + bundler.
//     3. External — `@stll/folio-core` is imported as an external, never
//                   bundled into the JS.
//
//   cli — runtime, types, externals, and the packed `folio` executable
//         (`folio --version` runs under Node from the installed bin link).
//
//   nuxt — the packed Nuxt module entry, runtime component, public types,
//          module metadata, and external package references.
//
// Exits non-zero on any failure. Run via `bun run validate-dist:<pkg>`.

import { panic } from "better-result";
import { $ } from "bun";
import { transform } from "lightningcss";
import { existsSync } from "node:fs";
import { mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import utf8BoundariesManifest from "../packages/utf8-boundaries/package.json";
import vueManifest from "../packages/vue/package.json";
import { installCleanRoomDependencies } from "./clean-room-install";
import { scanDistUrlTargets } from "./dist-url-targets";
import { createLiteralChecklist } from "./lib/literal-checklist";
import { moduleReferences, parseSourceModule } from "./lib/oxc-ast";
import { PUBLISHED_PACKAGES } from "./lib/published-packages";
import { runtimePackages, specifierPackage } from "./lib/runtime-packages";
import { scopeEditorCss } from "./lib/scoped-editor-css";
import {
  assertStandaloneInstall,
  buildAndPack,
  hostPeerInstallArgs,
  REACT_PEER_FLOOR,
  reactPeerInstallArgs,
} from "./packaged-consumer-lib";
import { escapedSourceImports } from "./packed-source-imports";
import { findUncoveredUtilities } from "./standalone-css-coverage";

const scanReactRules = createLiteralChecklist([
  ".folio-root",
  ".ProseMirror",
  ".prosemirror-editor-wrapper",
  ".folio-ai-host",
  ".folio-default-button",
]);
const scanVueRules = createLiteralChecklist([
  ".ep-root",
  ".basic-toolbar",
  ".ProseMirror",
]);
const scanReactSentinels = createLiteralChecklist([
  "react-stack-bottom-frame",
  "react-stack-top-frame",
  "__SECRET_INTERNALS_DO_NOT_USE",
  "__SECRET_INTERNALS_DO_NOT_USE_OR_YOU_WILL_BE_FIRED",
]);

const repoRoot = path.resolve(import.meta.dir, "..");
// Resolve the classic TypeScript compiler explicitly rather than via
// `.bin/tsc`. The clean-room check simulates a consumer on the stable JS
// compiler, so pin it to the `typescript` (6.x) package.
const tscBin = path.join(repoRoot, "node_modules", "typescript", "bin", "tsc");

const target = process.argv[2];
if (
  target !== "docx-core" &&
  target !== "utf8-boundaries" &&
  target !== "fonts" &&
  target !== "core" &&
  target !== "react" &&
  target !== "agents" &&
  target !== "cli" &&
  target !== "vue" &&
  target !== "nuxt"
) {
  panic(
    "usage: bun scripts/validate-dist.ts <utf8-boundaries|fonts|docx-core|core|react|agents|cli|vue|nuxt>",
  );
}

type CheckResult = { name: string; ok: boolean; detail: string };
const results: CheckResult[] = [];
const record = (name: string, ok: boolean, detail: string): void => {
  results.push({ name, ok, detail });
  console.log(
    `${ok ? "PASS" : "FAIL"}  ${name}${detail ? ` — ${detail}` : ""}`,
  );
};

const dirs: Record<string, string> = {
  "utf8-boundaries": path.join(repoRoot, "packages", "utf8-boundaries"),
  fonts: path.join(repoRoot, "packages", "fonts"),
  "docx-core": path.join(repoRoot, "packages", "docx-core"),
  core: path.join(repoRoot, "packages", "core"),
  react: path.join(repoRoot, "packages", "react"),
  agents: path.join(repoRoot, "packages", "agents"),
  cli: path.join(repoRoot, "packages", "cli"),
  vue: path.join(repoRoot, "packages", "vue"),
  nuxt: path.join(repoRoot, "packages", "nuxt"),
};
const docxCoreDir = dirs["docx-core"];
const utf8BoundariesDir = dirs["utf8-boundaries"];
const coreDir = dirs.core;

const packDir = await mkdtemp(path.join(tmpdir(), "folio-pack-"));
const docxCorePackDir = await mkdtemp(
  path.join(tmpdir(), "folio-docx-core-pack-"),
);
const utf8BoundariesPackDir = await mkdtemp(
  path.join(tmpdir(), "folio-utf8-boundaries-pack-"),
);
const fontsPackDir = await mkdtemp(path.join(tmpdir(), "folio-fonts-pack-"));
const corePackDir = await mkdtemp(path.join(tmpdir(), "folio-core-pack-"));
const agentsPackDir = await mkdtemp(path.join(tmpdir(), "folio-agents-pack-"));
const vuePackDir = await mkdtemp(path.join(tmpdir(), "folio-vue-pack-"));
const consumerDir = await mkdtemp(path.join(tmpdir(), "folio-consumer-"));

// core/react/agents carry source-shaped exports that prepare-publish
// rewrites; vue already ships dist-shaped exports (skip the transform).
const pkgDir = dirs[target];
const pkgName =
  PUBLISHED_PACKAGES.find(({ slug }) => slug === target)?.name ??
  panic("Missing published package", { target });
const tarball = await buildAndPack(pkgDir, packDir);

// Every package above docx-core depends on its sibling build. Pack it too so
// the clean room resolves coordinated workspace changes npm-style (no
// workspace leak). `overrides` pins transitive dependencies to these exact
// tarballs, since their next versions are not yet on a registry.
/** Packages with no folio dependency of their own, and no host peers. */
const isLeafTarget =
  target === "docx-core" || target === "utf8-boundaries" || target === "fonts";

let docxCoreTarball: string | null = null;
if (!isLeafTarget) {
  docxCoreTarball = await buildAndPack(docxCoreDir, docxCorePackDir);
}

const utf8BoundariesTarball =
  target === "utf8-boundaries"
    ? tarball
    : await buildAndPack(utf8BoundariesDir, utf8BoundariesPackDir);

// The adapters and the CLI install the bundled fonts.
const needsFonts =
  target === "react" ||
  target === "cli" ||
  target === "vue" ||
  target === "nuxt";
let fontsTarball: string | null = null;
if (target === "fonts") {
  fontsTarball = tarball;
} else if (needsFonts) {
  fontsTarball = await buildAndPack(dirs.fonts, fontsPackDir);
}

// react, agents, cli, and vue all depend on @stll/folio-core.
let coreTarball: string | null = null;
if (
  target === "react" ||
  target === "agents" ||
  target === "cli" ||
  target === "vue" ||
  target === "nuxt"
) {
  coreTarball = await buildAndPack(coreDir, corePackDir);
}

// The CLI runs @stll/folio-agents' tools; pack it so the clean room resolves
// the coordinated unpublished version.
let agentsTarball: string | null = null;
if (target === "cli") {
  agentsTarball = await buildAndPack(dirs.agents, agentsPackDir);
}

// The Nuxt module's runtime component delegates to @stll/folio-vue. Pack that
// adapter as well so the clean room exercises the coordinated unpublished
// dependency graph rather than resolving an older registry release.
let vueTarball: string | null = null;
if (target === "nuxt") {
  vueTarball = await buildAndPack(dirs.vue, vuePackDir);
}

console.log(`→ installing tarball into ${consumerDir}`);
const consumerPkg: Record<string, unknown> = {
  name: "folio-dist-consumer",
  version: "0.0.0",
  private: true,
  type: "module",
};
const overrides: Record<string, string> = {};
if (docxCoreTarball) {
  overrides["@stll/docx-core"] = docxCoreTarball;
}
if (target !== "utf8-boundaries") {
  overrides["@stll/utf8-boundaries"] = utf8BoundariesTarball;
}
if (fontsTarball && target !== "fonts") {
  overrides["@stll/folio-fonts"] = fontsTarball;
}
if (coreTarball) {
  overrides["@stll/folio-core"] = coreTarball;
}
if (agentsTarball) {
  overrides["@stll/folio-agents"] = agentsTarball;
}
if (vueTarball) {
  overrides["@stll/folio-vue"] = vueTarball;
}
if (Object.keys(overrides).length > 0) {
  consumerPkg.overrides = overrides;
}
await writeFile(
  path.join(consumerDir, "package.json"),
  `${JSON.stringify(consumerPkg, null, 2)}\n`,
);

const installArgs: string[] = [tarball];
if (!isLeafTarget) {
  installArgs.push(...hostPeerInstallArgs("standalone"));
}
if (fontsTarball && target !== "fonts") {
  installArgs.push(fontsTarball);
}
if (docxCoreTarball) {
  installArgs.push(docxCoreTarball);
}
if (target !== "utf8-boundaries" && target !== "fonts")
  installArgs.push(utf8BoundariesTarball);
if (target === "utf8-boundaries") {
  installArgs.push(
    ...Object.entries(utf8BoundariesManifest.peerDependencies).map(
      ([name, range]) => `${name}@${range}`,
    ),
  );
}
if (target === "react") {
  if (!coreTarball)
    panic("validate-dist: react needs a @stll/folio-core tarball");
  installArgs.push(coreTarball, ...reactPeerInstallArgs(), "use-intl@^4");
}
if (target === "agents") {
  if (!coreTarball)
    panic("validate-dist: agents needs a @stll/folio-core tarball");
  installArgs.push(coreTarball);
}
if (target === "cli") {
  if (!coreTarball || !agentsTarball) {
    panic(
      "validate-dist: cli needs @stll/folio-core and @stll/folio-agents tarballs",
    );
  }
  installArgs.push(coreTarball, agentsTarball);
}
if (target === "vue") {
  if (!coreTarball)
    panic("validate-dist: vue needs a @stll/folio-core tarball");
  installArgs.push(coreTarball, "vue@^3");
}
if (target === "nuxt") {
  if (!coreTarball || !vueTarball) {
    panic(
      "validate-dist: nuxt needs @stll/folio-core and @stll/folio-vue tarballs",
    );
  }
  installArgs.push(coreTarball, vueTarball, "vue@^3");
}
await installCleanRoomDependencies({ consumerDir, dependencies: installArgs });
if (!isLeafTarget)
  await assertStandaloneInstall({ consumerDir, packageName: pkgName });

const installedDir = path.join(
  consumerDir,
  "node_modules",
  ...pkgName.split("/"),
);
const installedDist = path.join(installedDir, "dist");
const escaped = await escapedSourceImports(installedDir);
record(
  "source: relative imports stay inside the package",
  escaped.length === 0,
  escaped.join(", "),
);

if (target === "core") {
  record(
    "hyphenation: licence ships alongside the dictionaries",
    existsSync(path.join(installedDir, "assets/hyphenation/LICENSE")),
    "assets/hyphenation/LICENSE",
  );
}

// --- runtime expectations ---------------------------------------------------
const runtimeExpect: Record<string, Record<string, string[]>> = {
  fonts: {
    "@stll/folio-fonts": [
      "FOLIO_FONT_PACKAGES",
      "FOLIO_FONT_FAMILIES",
      "FOLIO_FONT_FACES",
      "FOLIO_FONT_FILES",
      "FOLIO_FONTS_STYLESHEET",
      "folioFontPath",
    ],
    "@stll/folio-fonts/node": [
      "folioFontFiles",
      "createFolioFontFiles",
      "folioFontsDirectory",
    ],
  },
  "utf8-boundaries": {
    "@stll/utf8-boundaries": [
      "encodeUtf8",
      "decodeText",
      "createTextReader",
      "sliceText",
      "truncateGraphemes",
    ],
    "@stll/utf8-boundaries/oxlint": ["default"],
    "@stll/utf8-boundaries/testing": [
      "astralText",
      "boundaryTextCases",
      "assertTextRoundTrip",
    ],
  },
  "docx-core": {
    "@stll/docx-core": [
      "compileLegalSourceToDocx",
      "serializeDocumentToDocx",
      "validateDocxPackage",
    ],
    "@stll/docx-core/ops": [
      "applyDocumentOp",
      "applyDocumentOps",
      "DocumentOpRefusal",
    ],
    "@stll/docx-core/zip": [
      "ZipArchive",
      "ZipError",
      "ZIP_DEFAULT_READ_LIMITS",
    ],
    "@stll/docx-core/zip/stream": ["createZipStream", "zipStream", "ZipError"],
    "@stll/docx-core/projection": [
      "DocxProjectionError",
      "DocxProjectionInitializationError",
      "initializeDocxProjection",
      "projectCompressedDocx",
      "docxProjectionSchemaVersion",
      "projectCompressedDocxWithReviewFacts",
    ],
  },
  core: {
    "@stll/folio-core": ["createEmptyDocument", "createDocx", "deriveBlockId"],
    "@stll/folio-core/markdown": [
      "toMarkdown",
      "fromMarkdown",
      "toMarkdownResult",
    ],
    "@stll/folio-core/server": [
      "deriveBlockId",
      "createEmptyDocument",
      "createDocx",
      "createTableOfContentsField",
      "parseDocx",
      "FolioDocxReviewer",
      "applyFolioAIEditsToBuffer",
    ],
    "@stll/folio-core/redline": ["generateRedlineDocx"],
    "@stll/folio-core/text-shaping": [
      "getShaper",
      "parseSfnt",
      "subsetTrueType",
      "BIDI_DIRECTION",
    ],
    "@stll/folio-core/tiff-decoding": ["configureTiffDecoding"],
    "@stll/folio-core/hyphenation": [
      "configureHyphenationAssets",
      "preloadHyphenationDictionaries",
      "HYPHENATION_DICTIONARY_IDS",
    ],
    "@stll/folio-core/types/block-id": ["deriveBlockId", "isFolioBlockId"],
  },
  react: {
    "@stll/folio-react": [
      "DocxEditor",
      "FolioUIProvider",
      "FormattingBar",
      "createDocx",
    ],
    "@stll/folio-react/dialogs": [
      "WatermarkDialog",
      "HyperlinkDialog",
      "InsertTableDialog",
      "InsertImageDialog",
      "PasteSpecialDialog",
      "SplitCellDialog",
    ],
    "@stll/folio-react/messages": [
      "configureFolioMessageAssets",
      "getFolioMessages",
      "FOLIO_LOCALES",
      "isFolioLocale",
      "loadFolioMessages",
      "preloadFolioMessages",
    ],
  },
  agents: {
    "@stll/folio-agents": [
      "getFolioToolDefinitions",
      "executeFolioToolCall",
      "toAnthropicTools",
      "toOpenAITools",
      "createReviewerBridge",
      "createEditorRefBridge",
      "FOLIO_AGENT_TOOLS",
      "parseSuggestChangesInput",
      "parseAddCommentInput",
    ],
  },
  cli: {
    "@stll/folio-cli": ["runFolioCli"],
    "@stll/folio-cli/editor-lease": [
      "acquireEditorLease",
      "keepEditorLeaseAlive",
      "watchFlushRequests",
      "acquireLeaseForWrite",
    ],
    "@stll/folio-cli/save": ["saveDocumentBytes"],
  },
  vue: {
    "@stll/folio-vue": [
      "DocxEditor",
      "createDocx",
      "useWheelZoom",
      "i18nPlugin",
    ],
    "@stll/folio-vue/composables": ["useDocxEditor", "useZoom", "useWheelZoom"],
    "@stll/folio-vue/dialogs": [
      "WatermarkDialog",
      "HyperlinkDialog",
      "InsertTableDialog",
      "InsertImageDialog",
      "PasteSpecialDialog",
      "SplitCellDialog",
    ],
  },
  nuxt: {
    "@stll/folio-nuxt": ["default"],
  },
};

// The messages subpath must return a live `{ folio }` catalog for a bundled and
// a fallback locale, not merely export a name.
const messagesRuntimeCheck =
  target === "react"
    ? `
try {
  const m = await import("@stll/folio-react/messages");
  for (const loc of ["en", "xx"]) {
    const msgs = m.getFolioMessages(loc);
    if (!msgs || typeof msgs !== "object" || !("folio" in msgs)) {
      failed = true;
      console.error("getFolioMessages(" + JSON.stringify(loc) + ") did not resolve to a folio catalog");
    }
  }
} catch (err) { failed = true; console.error("messages subpath threw: " + (err?.message ?? err)); }
`
    : "";

// The shaper must load from the bytes of its exported asset, which is how a
// runtime that cannot fetch package files (a single-file executable) uses it.
const shaperBytesRuntimeCheck =
  target === "core"
    ? `
try {
  const { readFileSync } = await import("node:fs");
  const { fileURLToPath } = await import("node:url");
  const { getShaper } = await import("@stll/folio-core/text-shaping");
  const wasm = readFileSync(fileURLToPath(import.meta.resolve("@stll/folio-core/text-shaping/wasm")));
  const shaper = await getShaper({ wasm });
  const line = shaper.resolveBidi({ text: "a\\u05d0", direction: "ltr" });
  if (line.levels.join() !== "0,1") {
    failed = true;
    console.error("the shaper loaded from bytes resolved unexpected levels: " + line.levels.join());
  }
} catch (err) { failed = true; console.error("shaper from bytes threw: " + (err?.message ?? err)); }
`
    : "";

// Node cannot fetch file URLs. The browser smoke exercises the default URL.
const projectionBytesRuntimeCheck =
  target === "docx-core"
    ? `
const { readFileSync } = await import("node:fs");
const kernel = await import("@stll/docx-core/projection");
const wasm = readFileSync(new URL("./node_modules/@stll/docx-core/src/generated/docx_kernel_bg.wasm", import.meta.url));
await kernel.initializeDocxProjection({ wasm });
if (!(await kernel.docxProjectionSchemaVersion() > 0)) {
  failed = true;
  console.error("projection returned an invalid schema version");
}
`
    : "";

// Every hyphenation dictionary must load from the installed package's data
// files, and from the parsed file handed over instead.
const hyphenationRuntimeCheck =
  target === "core"
    ? `
try {
  const { readFileSync } = await import("node:fs");
  const { fileURLToPath } = await import("node:url");
  const hyphenation = await import("@stll/folio-core/hyphenation");
  const loaded = await hyphenation.preloadHyphenationDictionaries(hyphenation.HYPHENATION_DICTIONARY_IDS);
  if (loaded.isErr()) {
    failed = true;
    console.error("hyphenation dictionaries did not load from the package: " + loaded.error.message);
  }
  const file = fileURLToPath(import.meta.resolve("@stll/folio-core/hyphenation/en-us.json"));
  if (!Array.isArray(JSON.parse(readFileSync(file, "utf8")))) {
    failed = true;
    console.error("the exported en-us hyphenation dictionary is not pattern data");
  }
} catch (err) { failed = true; console.error("hyphenation threw: " + (err?.message ?? err)); }
`
    : "";

// A translated catalog must load as UTF-8 data from the installed package,
// not from JavaScript carried by the editor bundle.
const localeCatalogRuntimeCheck = (extension: ".js" | ".ts") =>
  target === "core"
    ? `
try {
  const { readFileSync } = await import("node:fs");
  const { fileURLToPath } = await import("node:url");
  const messagesEntry = "@stll/folio-core/i18n/messages";
  const messages = await import(messagesEntry);
  if (!import.meta.resolve(messagesEntry).endsWith("${extension}") ||
      messages.getFolioMessages("en").folio.bold !== "Bold") {
    failed = true;
    console.error("unexpected messages entry or English fallback");
  }
  const { isDeepStrictEqual } = await import("node:util");
  for (const locale of messages.FOLIO_LOCALES) {
    const loaded = await messages.loadFolioMessages(locale);
    const specifier = "@stll/folio-core/i18n/messages/" + locale;
    if (!import.meta.resolve(specifier).endsWith("${extension}")) {
      failed = true;
      console.error("unexpected locale entry format for " + locale);
    }
    const entry = await import(specifier);
    if (!isDeepStrictEqual(loaded, entry.messages)) {
      failed = true;
      console.error("locale entry and loaded messages differ for " + locale);
    }
    if (locale === "en") continue;
    const file = fileURLToPath(import.meta.resolve("@stll/folio-core/i18n/" + locale + ".json"));
    if (!isDeepStrictEqual(JSON.parse(readFileSync(file, "utf8")), loaded)) {
      failed = true;
      console.error("the exported locale asset differs for " + locale);
    }
  }
  if ((await messages.loadFolioMessages("cs-CZ")).folio.bold !== "Tučné") {
    failed = true;
    console.error("the Czech locale data returned an unexpected bold label");
  }
} catch (err) { failed = true; console.error("locale catalog threw: " + (err?.message ?? err)); }
`
    : "";

// The tarball must carry every file the catalogue and the stylesheet name, and
// the Node reader must find them from wherever the package is installed.
const fontsRuntimeCheck =
  target === "fonts"
    ? `
try {
  const { existsSync, readFileSync } = await import("node:fs");
  const { fileURLToPath } = await import("node:url");
  const { FOLIO_FONT_FILES, FOLIO_FONT_FACES } = await import("@stll/folio-fonts");
  const { folioFontFiles } = await import("@stll/folio-fonts/node");
  const root = new URL("./node_modules/@stll/folio-fonts/", import.meta.url);
  const absent = FOLIO_FONT_FILES.filter((file) => !existsSync(fileURLToPath(new URL(file, root))));
  if (absent.length > 0) {
    failed = true;
    console.error("catalogued files missing from the tarball: " + absent.slice(0, 5).join(", "));
  }
  const css = readFileSync(fileURLToPath(import.meta.resolve("@stll/folio-fonts/fonts.css")), "utf8");
  const urls = [...css.matchAll(/url\\(([^)]+)\\)/g)].map((match) => match[1]);
  const expected = FOLIO_FONT_FACES.flatMap((face) => face.woff === null ? ["./" + face.woff2] : ["./" + face.woff2, "./" + face.woff]);
  if (urls.join() !== expected.join() || urls.some((url) => !existsSync(fileURLToPath(new URL(url, root))))) {
    failed = true;
    console.error("fonts.css names " + urls.length + " files where the catalogue lists " + expected.length + ", or a file the tarball lacks");
  }
  const face = FOLIO_FONT_FACES.find((candidate) => candidate.woff !== null);
  const [packageName, ...rest] = face.woff.slice("fonts/".length).split("/");
  const bytes = folioFontFiles.read(packageName, rest.join("/"));
  if (bytes === null || String.fromCharCode(...bytes.subarray(0, 4)) !== "wOFF") {
    failed = true;
    console.error("the Node reader did not return " + face.woff + " from the installed package");
  }
  if (!existsSync(fileURLToPath(import.meta.resolve("@stll/folio-fonts/" + face.woff2)))) {
    failed = true;
    console.error("a face does not resolve by its package path: " + face.woff2);
  }
} catch (err) { failed = true; console.error("fonts check threw: " + (err?.message ?? err)); }
`
    : "";

const nuxtRuntimeCheck =
  target === "nuxt"
    ? `
try {
  const component = await import("./node_modules/@stll/folio-nuxt/dist/runtime/components/DocxEditor.js");
  if (!("default" in component)) {
    failed = true;
    console.error("Nuxt runtime DocxEditor has no default export");
  }
} catch (err) { failed = true; console.error("Nuxt runtime component threw: " + (err?.message ?? err)); }
`
    : "";

// --- Check 1: runtime ESM import -------------------------------------------
const runtimeScript = `
const expect = ${JSON.stringify(runtimeExpect[target])};
let failed = false;
for (const [spec, names] of Object.entries(expect)) {
  try {
    const mod = await import(spec);
    const missing = names.filter((n) => !(n in mod));
    if (missing.length) { failed = true; console.error("missing from " + spec + ": " + missing.join(", ")); }
  } catch (err) { failed = true; console.error("import threw for " + spec + ": " + (err?.message ?? err)); }
}
${messagesRuntimeCheck}
${shaperBytesRuntimeCheck}
${projectionBytesRuntimeCheck}
${hyphenationRuntimeCheck}
${localeCatalogRuntimeCheck(".js")}
${fontsRuntimeCheck}
${nuxtRuntimeCheck}
process.exit(failed ? 1 : 0);
`;
const runtimeFile = path.join(consumerDir, "runtime-check.mjs");
await writeFile(runtimeFile, runtimeScript);
const runtime = await $`node ${runtimeFile}`.cwd(consumerDir).nothrow().quiet();
const runtimeSubpaths = Object.keys(runtimeExpect[target] ?? {}).length;
record(
  `runtime: ESM import of ${runtimeSubpaths} subpath(s)`,
  runtime.exitCode === 0,
  runtime.exitCode === 0
    ? "all subpaths load with expected exports"
    : runtime.stderr.toString().trim() || "non-zero exit",
);

if (target === "core" || target === "docx-core") {
  const files = await readdir(installedDir, { recursive: true });
  if (target === "core") {
    const inputs = files.filter(
      (file) =>
        file.startsWith(`src${path.sep}i18n${path.sep}`) &&
        (file.endsWith(".json") || file.endsWith(".md")),
    );
    record(
      "i18n: only runtime catalogs are packed",
      inputs.length === 0,
      inputs.join(", "),
    );
  }
  const binaries = files.filter((file) => file.endsWith(".wasm"));
  record(
    "wasm: one binary shared by source and dist",
    binaries.length === 1,
    binaries.join(", "),
  );
  const entry =
    target === "core"
      ? "@stll/folio-core/text-shaping"
      : "@stll/docx-core/projection";
  const aotFile = path.join(consumerDir, "aot-runtime.mjs");
  await writeFile(
    aotFile,
    `
let failed = !import.meta.resolve("${entry}").endsWith(".ts");
if (failed) console.error("AOT did not select the TypeScript entry");
${shaperBytesRuntimeCheck}
${projectionBytesRuntimeCheck}
${localeCatalogRuntimeCheck(".ts")}
process.exit(failed ? 1 : 0);
`,
  );
  const result = await $`bun --conditions=aot ${aotFile}`
    .cwd(consumerDir)
    .nothrow()
    .quiet();
  record(
    "Bun AOT initializes the packed runtime",
    result.exitCode === 0,
    result.stderr.toString().trim(),
  );
}

// --- Check 1b (cli only): the packed executable runs -----------------------
if (target === "cli") {
  const installed = (await Bun.file(
    path.join(installedDir, "package.json"),
  ).json()) as {
    version: string;
  };
  const bin = path.join(consumerDir, "node_modules", ".bin", "folio");
  const run = await $`node ${bin} --version`.cwd(consumerDir).nothrow().quiet();
  const printed = run.stdout.toString().trim();
  record(
    "bin: folio --version runs under Node",
    run.exitCode === 0 && printed === installed.version,
    run.exitCode === 0
      ? `printed ${printed}`
      : run.stderr.toString().trim().slice(0, 400) || "non-zero exit",
  );
}

// --- Check 2: types resolve under node16 AND bundler ------------------------
const consumerTsByTarget: Record<string, string> = {
  fonts: `
import {
  FOLIO_FONT_FACES,
  FOLIO_FONT_PACKAGES,
  folioFontPath,
  type FolioFontFace,
  type FolioFontFamilyName,
} from "@stll/folio-fonts";
import {
  createFolioFontFiles,
  folioFontFiles,
  type FolioFontFiles,
} from "@stll/folio-fonts/node";

const family: FolioFontFamilyName = "Carlito";
const face: FolioFontFace | undefined = FOLIO_FONT_FACES[0];
const files: FolioFontFiles = createFolioFontFiles(new URL("./fonts/", import.meta.url));
const bytes: Uint8Array | null = folioFontFiles.read(FOLIO_FONT_PACKAGES[family], "unicode.json");
export const used = [face, files, bytes, folioFontPath("carlito", "LICENSE")];
`,
  "utf8-boundaries": `
import {
  encodeUtf8,
  createTextReader,
  truncateGraphemes,
} from "@stll/utf8-boundaries";
import plugin from "@stll/utf8-boundaries/oxlint";
import {
  astralText,
  boundaryTextCases,
  assertTextRoundTrip,
} from "@stll/utf8-boundaries/testing";

const decoded = createTextReader().read(encodeUtf8(truncateGraphemes("👩🏽‍⚖️x", 1)));
export const used = [decoded, plugin, astralText, boundaryTextCases, assertTextRoundTrip];
export type Surface = typeof plugin;
`,
  "docx-core": `
import {
  compileLegalSourceToDocx,
  serializeDocumentToDocx,
  validateDocxPackage,
  type Document,
} from "@stll/docx-core";
import type { Paragraph, Run } from "@stll/docx-core/model";
import { applyDocumentOp, type DocumentOp } from "@stll/docx-core/ops";
import {
  initializeDocxProjection,
  projectCompressedDocx,
  projectCompressedDocxWithReviewFacts,
  type DocxPackageProjectionWire,
  type DocxProjectionFormattingCompleteness,
  type DocxProjectionFormattingFamily,
  type DocxProjectionFormattingFamilyStatus,
  type DocxProjectionWire,
} from "@stll/docx-core/projection";

export const used = [
  compileLegalSourceToDocx,
  serializeDocumentToDocx,
  validateDocxPackage,
  applyDocumentOp,
  initializeDocxProjection,
  projectCompressedDocx,
  projectCompressedDocxWithReviewFacts,
];
export type Surface = [
  Document,
  Paragraph,
  Run,
  DocumentOp,
  DocxProjectionWire,
  DocxProjectionFormattingCompleteness,
  DocxProjectionFormattingFamily,
  DocxProjectionFormattingFamilyStatus,
  DocxPackageProjectionWire,
];
`,
  core: `
import {
  createEmptyDocument,
  createDocx,
  type Document,
} from "@stll/folio-core";
import {
  fromMarkdown,
  toMarkdown,
  type MarkdownOptions,
} from "@stll/folio-core/markdown";
import {
  generateRedlineDocx,
  type GenerateRedlineDocxResult,
} from "@stll/folio-core/redline";
import { deriveBlockId, type FolioBlockId } from "@stll/folio-core/server";
import { isFolioBlockId } from "@stll/folio-core/types/block-id";

export const used = [createEmptyDocument, createDocx, fromMarkdown, toMarkdown, generateRedlineDocx, deriveBlockId, isFolioBlockId];
export type Surface = [Document, MarkdownOptions, GenerateRedlineDocxResult, FolioBlockId];
`,
  react: `
import {
  DocxEditor,
  FolioUIProvider,
  createDocx,
  type DocxEditorProps,
} from "@stll/folio-react";
import {
  getFolioMessages,
  type FolioMessages,
} from "@stll/folio-react/messages";

export const used = [DocxEditor, FolioUIProvider, createDocx, getFolioMessages];
export type Surface = [DocxEditorProps, FolioMessages];
`,
  agents: `
import {
  getFolioToolDefinitions,
  executeFolioToolCall,
  toAnthropicTools,
  toOpenAITools,
  createReviewerBridge,
  createEditorRefBridge,
  FOLIO_AGENT_TOOLS,
} from "@stll/folio-agents";

export const used = [
  getFolioToolDefinitions,
  executeFolioToolCall,
  toAnthropicTools,
  toOpenAITools,
  createReviewerBridge,
  createEditorRefBridge,
  FOLIO_AGENT_TOOLS,
];
`,
  cli: `
import { runFolioCli, type FolioCliIo } from "@stll/folio-cli";

export const used = [runFolioCli];
export type Surface = [FolioCliIo];
`,
  vue: `
import { DocxEditor, createDocx, type DocxEditorProps } from "@stll/folio-vue";
import { useDocxEditor, useZoom } from "@stll/folio-vue/composables";

export const used = [DocxEditor, createDocx, useDocxEditor, useZoom];
export type Surface = [DocxEditorProps];
`,
  nuxt: `
import folioNuxt, { type ModuleOptions } from "@stll/folio-nuxt";
import DocxEditor from "./node_modules/@stll/folio-nuxt/dist/runtime/components/DocxEditor.js";

export const used = [folioNuxt, DocxEditor];
export type Surface = ModuleOptions;
`,
};
const consumerTs =
  consumerTsByTarget[target] ??
  panic(`validate-dist: no consumer.ts for ${target}`);
await writeFile(path.join(consumerDir, "consumer.ts"), consumerTs);

const baseCompilerOptions = {
  target: "es2022",
  jsx: "react-jsx",
  strict: true,
  skipLibCheck: true,
  noEmit: true,
  lib: ["es2022", "dom", "dom.iterable"],
};
const tsconfigs: Record<string, { module: string; moduleResolution: string }> =
  {
    node16: { module: "node16", moduleResolution: "node16" },
    bundler: { module: "preserve", moduleResolution: "bundler" },
  };
// vue's declarations come from vite-plugin-dts, which emits extensionless
// relative re-exports (`export * from './useZoom'`). Those resolve under
// `bundler` (what Vite/Nuxt consumers use) but not under node16/nodenext ESM,
// which requires explicit `.js` specifiers. Vue/Nuxt consumers use bundler
// resolution, so check that here; node16-clean declarations are a pre-existing
// vue build gap tracked separately. core/react/agents stay checked in both.
const typeCheckModes =
  target === "vue"
    ? Object.entries(tsconfigs).filter(([mode]) => mode === "bundler")
    : Object.entries(tsconfigs);
const typeCheckReactVersions =
  target === "react" ? [REACT_PEER_FLOOR.version] : [null];
for (const reactVersion of typeCheckReactVersions) {
  if (reactVersion !== null) {
    await installCleanRoomDependencies({
      consumerDir,
      dependencies: reactPeerInstallArgs(),
    });
  }

  const typeChecks = await Promise.all(
    typeCheckModes.map(async ([mode, opts]) => {
      const reactSuffix = reactVersion === null ? "" : `.react-${reactVersion}`;
      const file = path.join(
        consumerDir,
        `tsconfig.${mode}${reactSuffix}.json`,
      );
      await writeFile(
        file,
        `${JSON.stringify(
          {
            compilerOptions: { ...baseCompilerOptions, ...opts },
            files: ["consumer.ts"],
          },
          null,
          2,
        )}\n`,
      );
      const tc = await $`${tscBin} -p ${file}`
        .cwd(consumerDir)
        .nothrow()
        .quiet();
      return { mode, tc };
    }),
  );
  for (const { mode, tc } of typeChecks) {
    const reactLabel =
      reactVersion === null ? "" : `, React ${reactVersion} types`;
    record(
      `types: tsc --noEmit (moduleResolution: ${mode}${reactLabel})`,
      tc.exitCode === 0,
      tc.exitCode === 0
        ? "consumer typechecks against published .d.ts"
        : `${tc.stdout.toString().trim()}${tc.stderr.toString().trim()}`.slice(
            0,
            400,
          ),
    );
  }
}

// --- Check 3 (react only): bundled stylesheet -------------------------------
/** The one bare import that brings in the bundled fonts. */
const FOLIO_FONTS_IMPORT = /@import\s*["']@stll\/folio-fonts\/fonts\.css["']/gu;
/** Font data a stylesheet would carry if the font import had been inlined. */
const FONT_DATA_INLINED =
  /url\([^)]*(?:@fontsource|folio-fonts|\.woff2?\b)|url\(["']?data:font/u;
const fontsStylesheetInstalled = existsSync(
  path.join(consumerDir, "node_modules", "@stll", "folio-fonts", "fonts.css"),
);
if (target === "react") {
  const cssPath = path.join(installedDist, "editor.css");
  if (!existsSync(cssPath)) {
    record("css: dist/editor.css present", false, "missing from tarball");
  } else {
    const css = await readFile(cssPath, "utf-8");
    const fontImports = css.match(FOLIO_FONTS_IMPORT) ?? [];
    const { missing: missingRules } = scanReactRules(css);
    // The fonts must stay a bare @import, never inlined as font data.
    const fontsourceInlined = FONT_DATA_INLINED.test(css);

    let parses = true;
    let parseDetail = "";
    try {
      transform({
        filename: "editor.css",
        code: Buffer.from(css),
        minify: false,
      });
    } catch (error) {
      parses = false;
      parseDetail = error instanceof Error ? error.message : String(error);
    }

    const ok =
      css.length > 10_000 &&
      parses &&
      missingRules.length === 0 &&
      fontImports.length === 1 &&
      fontsStylesheetInstalled &&
      !fontsourceInlined;
    const detail = ok
      ? `${(css.length / 1024).toFixed(1)} kB, @stll/folio-fonts import preserved and installed, all bundled rules present`
      : [
          css.length <= 10_000 && `too small (${css.length}B)`,
          !parses && `invalid CSS: ${parseDetail}`,
          missingRules.length > 0 &&
            `missing rules: ${missingRules.join(", ")}`,
          fontImports.length !== 1 &&
            `${fontImports.length} @stll/folio-fonts imports, not 1`,
          !fontsStylesheetInstalled &&
            "@stll/folio-fonts/fonts.css is not installed beside the adapter",
          fontsourceInlined && "font data appears inlined",
        ]
          .filter(Boolean)
          .join("; ");
    record("css: bundled, valid, font import preserved", ok, detail);
  }

  // --- Check 3b: self-sufficient standalone.css -----------------------------
  // Same document + chrome CSS as editor.css PLUS pre-compiled Tailwind
  // utilities scoped under `.folio-root`, so a consumer needs no Tailwind of
  // their own. Must be fully compiled (no un-expanded `@tailwind`/`@config`/
  // `@source` directives), carry scoped utilities + token fallbacks, and still
  // preserve the @stll/folio-fonts `@import`.
  const standalonePath = path.join(installedDist, "standalone.css");
  if (!existsSync(standalonePath)) {
    record("css: dist/standalone.css present", false, "missing from tarball");
  } else {
    const css = await readFile(standalonePath, "utf-8");
    const fontImports = css.match(FOLIO_FONTS_IMPORT) ?? [];
    // Scoped utilities (`.folio-root .<utility>`) plus low-specificity token
    // fallbacks are what make the sheet self-sufficient.
    const hasScopedUtilities = /\.folio-root \.[a-z]/u.test(css);
    const hasTokenFallback =
      /:where\(\.folio-root\)/u.test(css) && css.includes("--popover:");
    const hasDocRules =
      css.includes(".ProseMirror") && css.includes(".folio-default-button");
    // No Tailwind source directive may survive into the shipped file.
    const uncompiled = /@tailwind\b|@config\b|@source\b|@apply\b/u.test(css);
    const fontsourceInlined = FONT_DATA_INLINED.test(css);

    let parses = true;
    let parseDetail = "";
    try {
      transform({
        filename: "standalone.css",
        code: Buffer.from(css),
        minify: false,
      });
    } catch (error) {
      parses = false;
      parseDetail = error instanceof Error ? error.message : String(error);
    }

    const ok =
      css.length > 10_000 &&
      parses &&
      hasScopedUtilities &&
      hasTokenFallback &&
      hasDocRules &&
      !uncompiled &&
      fontImports.length === 1 &&
      !fontsourceInlined;
    const detail = ok
      ? `${(css.length / 1024).toFixed(1)} kB, scoped utilities + token fallbacks + doc rules, @stll/folio-fonts import preserved`
      : [
          css.length <= 10_000 && `too small (${css.length}B)`,
          !parses && `invalid CSS: ${parseDetail}`,
          !hasScopedUtilities && "no `.folio-root .<utility>` rules",
          !hasTokenFallback && "no `:where(.folio-root)` token fallbacks",
          !hasDocRules && "missing bundled document/chrome rules",
          uncompiled && "un-expanded Tailwind directive present",
          fontImports.length !== 1 &&
            `${fontImports.length} @stll/folio-fonts imports, not 1`,
          fontsourceInlined && "font data appears inlined",
        ]
          .filter(Boolean)
          .join("; ");
    record(
      "css: standalone.css self-sufficient (scoped utilities + tokens)",
      ok,
      detail,
    );
  }
}

// --- Check 3 (vue only): bundled stylesheet ---------------------------------
// The vue adapter ships a single `dist/folio-vue.css` (the `./editor.css`
// export). Assert it is present, parses, and carries the editor's document +
// chrome rules — a minimal but real check that the packed CSS is usable.
if (target === "vue") {
  const cssPath = path.join(installedDist, "folio-vue.css");
  if (!existsSync(cssPath)) {
    record("css: dist/folio-vue.css present", false, "missing from tarball");
  } else {
    const css = await readFile(cssPath, "utf-8");
    const { missing: missingRules } = scanVueRules(css);

    let parses = true;
    let parseDetail = "";
    try {
      transform({
        filename: "folio-vue.css",
        code: Buffer.from(css),
        minify: false,
      });
    } catch (error) {
      parses = false;
      parseDetail = error instanceof Error ? error.message : String(error);
    }

    // A generic editor rule reaches this editor alone.
    const scoped = parses && scopeEditorCss(css) === css;

    const ok =
      css.length > 5_000 && parses && scoped && missingRules.length === 0;
    const detail = ok
      ? `${(css.length / 1024).toFixed(1)} kB, editor rules present`
      : [
          css.length <= 5_000 && `too small (${css.length}B)`,
          !parses && `invalid CSS: ${parseDetail}`,
          missingRules.length > 0 &&
            `missing rules: ${missingRules.join(", ")}`,
          parses && !scoped && "generic editor rules reach the host's page",
        ]
          .filter(Boolean)
          .join("; ");
    record("css: bundled folio-vue.css present and valid", ok, detail);
  }
}

// --- Check 4: externals not bundled into the JS -----------------------------
// Recurse: @stll/folio-core ships a source-mirrored dist tree, so the dep
// imports live in nested modules, not only at the dist root.
const jsFiles = (await readdir(installedDist, { recursive: true })).filter(
  (f) => f.endsWith(".js") || f.endsWith(".mjs"),
);
const jsContents = await Promise.all(
  jsFiles.map(async (f) => ({
    file: f,
    code: await readFile(path.join(installedDist, f), "utf-8"),
  })),
);
const allJs = jsContents.map((c) => c.code).join("\n");
if (target === "vue")
  record(
    "css: the editor's root carries the scope of its rules",
    allJs.includes("docx-editor-vue folio-root "),
    "the built component names the scope class",
  );
// Tell-tale internals that only exist if React's source were bundled.
const { present: leaked } = scanReactSentinels(allJs);
// Runtime externals used by each built package must appear as import
// specifiers, never bundled. Type-only dependencies do not survive in JS and
// therefore cannot be asserted here.
const externalsByTarget: Record<string, string[]> = {
  "utf8-boundaries": ["better-result", "fast-check"],
  fonts: ["node:fs", "node:path", "node:url"],
  "docx-core": ["better-result", "@stll/utf8-boundaries"],
  core: ["prosemirror-state", "prosemirror-model", "@stll/utf8-boundaries"],
  react: [
    "react",
    "react-dom",
    "react/jsx-runtime",
    "react/compiler-runtime",
    "@stll/folio-core",
  ],
  agents: ["@stll/folio-core"],
  cli: [
    "@stll/folio-core",
    "@stll/folio-agents",
    "@stll/folio-fonts",
    "@modelcontextprotocol/server",
  ],
  nuxt: ["@nuxt/kit", "@stll/folio-vue"],
};
const expectedExternals = externalsByTarget[target] ?? [];
const notExternalized = expectedExternals.filter(
  (p) =>
    !new RegExp(`["']${p.replace(/\//gu, "\\/")}(?:/[^"']*)?["']`, "u").test(
      allJs,
    ),
);
// The Vue build leaves every package its manifest declares to the consumer;
// any other package it imports would be missing from the install, and any
// package it inlined ships a second copy (Rolldown keeps the module path).
const vuePackages = runtimePackages(vueManifest);
const vueOutputs =
  target === "vue"
    ? await Promise.all(
        (await readdir(installedDist, { recursive: true }))
          .filter((file) => /\.(?:js|mjs|cjs)$/u.test(file))
          .map(async (file) =>
            parseSourceModule(
              file,
              await readFile(path.join(installedDist, file), "utf-8"),
            ),
          ),
      )
    : [];
const undeclaredImports = [
  ...new Set(
    vueOutputs.flatMap(({ program }) =>
      moduleReferences(program).flatMap(({ specifier }) => {
        const name = specifierPackage(specifier);
        return name === null || vuePackages.has(name) ? [] : [name];
      }),
    ),
  ),
];
const packageInlined = vueOutputs.some(({ text }) =>
  text.includes("node_modules/"),
);
const dataFontInlined = /["']data:font|["']data:application\/font/u.test(allJs);
const externalOk =
  leaked.length === 0 &&
  notExternalized.length === 0 &&
  undeclaredImports.length === 0 &&
  !packageInlined &&
  !dataFontInlined;
const externalLabels: Record<string, string> = {
  "utf8-boundaries": "external: better-result and fast-check stay external",
  fonts: "external: Node built-ins only, no runtime dependency",
  "docx-core": "external: better-result and utf8-boundaries stay external",
  core: "external: React never bundled; deps stay external",
  react:
    "external: React / compiler runtime / ProseMirror / @stll/folio-core not bundled",
  agents: "external: @stll/folio-core not bundled into JS",
  cli: "external: @stll/folio-core / @stll/folio-agents / @stll/folio-fonts / MCP server SDK not bundled into JS",
  vue: "external: only packages the manifest declares are imported, none inlined",
  nuxt: "external: Nuxt Kit / @stll/folio-vue not bundled into JS",
};
const externalPassDetail =
  target === "vue"
    ? `${vuePackages.size} declared packages left to the consumer; none inlined`
    : `${expectedExternals.length} externals imported by specifier; no bundled internals`;
record(
  externalLabels[target] ?? "external: declared externals not bundled into JS",
  externalOk,
  externalOk
    ? externalPassDetail
    : [
        leaked.length > 0 &&
          `bundled React internals found: ${leaked.join(", ")}`,
        notExternalized.length > 0 &&
          `not imported as external: ${notExternalized.join(", ")}`,
        undeclaredImports.length > 0 &&
          `imports packages the manifest does not declare: ${undeclaredImports.join(", ")}`,
        packageInlined && "an installed package is inlined",
        dataFontInlined && "font data inlined in JS",
      ]
        .filter(Boolean)
        .join("; "),
);

if (target === "utf8-boundaries") {
  const declarationFiles = (
    await readdir(installedDist, { recursive: true })
  ).filter((file) => file.endsWith(".d.ts"));
  const declarationContents = await Promise.all(
    declarationFiles.map(async (file) => ({
      file,
      code: await readFile(path.join(installedDist, file), "utf-8"),
    })),
  );
  const declarationByEntry = new Map(
    declarationContents.map(({ file, code }) => [file, code]),
  );
  const expectedTypePeers = [{ file: "testing.d.ts", peer: "fast-check" }];
  const missingTypePeers = expectedTypePeers.filter(
    ({ file, peer }) => !declarationByEntry.get(file)?.includes(`"${peer}"`),
  );
  record(
    "types: the testing peer stays external",
    missingTypePeers.length === 0,
    missingTypePeers.length === 0
      ? "fast-check remains a declaration import"
      : `missing peer declaration import(s): ${missingTypePeers.map(({ file, peer }) => `${file} → ${peer}`).join(", ")}`,
  );
}

// --- Check (react only): standalone.css covers every utility the JS uses ----
// Every Tailwind utility a shipped component references must have a generated
// rule in the packed standalone.css. Fails if a class in the dist JS was not
// picked up by the standalone compile (a `@source` glob that missed a new
// component dir, a stale build), which would leave a consumer on the standalone
// path with an unstyled control and no error.
if (target === "react") {
  const standalonePath = path.join(installedDist, "standalone.css");
  if (!existsSync(standalonePath)) {
    record(
      "css: standalone.css utility coverage",
      false,
      "standalone.css missing from tarball",
    );
  } else {
    const standaloneCss = await readFile(standalonePath, "utf-8");
    const { candidates, uncovered } = findUncoveredUtilities({
      jsFiles: jsContents,
      standaloneCss,
    });
    record(
      "css: standalone.css covers every utility used in dist JS",
      uncovered.length === 0,
      uncovered.length === 0
        ? `${candidates} utility class(es) referenced, all present in standalone.css`
        : `missing from standalone.css: ${uncovered.join(", ")}`,
    );
  }
}

// The Nuxt module ships a metadata file that Nuxt reads before the module runs.
// Importing the runtime entry does not reach it, so guard its packed presence
// and essential identity. The list is exact: any other file means the build
// pulled another package's sources in.
if (target === "nuxt") {
  const expectedFiles = [
    "module.d.mts",
    "module.json",
    "module.mjs",
    "runtime/components/DocxEditor.d.ts",
    "runtime/components/DocxEditor.js",
  ];
  const shippedFiles = [
    ...new Bun.Glob("**/*").scanSync({ cwd: installedDist, dot: true }),
  ];
  const missingFiles = expectedFiles.filter(
    (file) => !shippedFiles.includes(file),
  );
  const extraFiles = shippedFiles.filter(
    (file) => !expectedFiles.includes(file),
  );
  record(
    "nuxt: exactly the module, runtime, metadata, and declarations ship",
    missingFiles.length === 0 && extraFiles.length === 0,
    missingFiles.length === 0 && extraFiles.length === 0
      ? `${expectedFiles.length} files present`
      : `missing: ${missingFiles.join(", ") || "none"}; unexpected: ${extraFiles.join(", ") || "none"}`,
  );

  const metadataPath = path.join(installedDist, "module.json");
  if (existsSync(metadataPath)) {
    const metadata: unknown = JSON.parse(await readFile(metadataPath, "utf-8"));
    const metadataOk =
      typeof metadata === "object" &&
      metadata !== null &&
      "name" in metadata &&
      metadata.name === "@stll/folio-nuxt" &&
      "configKey" in metadata &&
      metadata.configKey === "docxEditor";
    record(
      "nuxt: packed module metadata identifies the public module",
      metadataOk,
      metadataOk
        ? "name and configKey match"
        : "module.json identity is invalid",
    );
  }
}

// --- Check: `new URL(..., import.meta.url)` targets ship in dist ------------
// Every asset a published module references via `new URL("<rel>",
// import.meta.url)` (worker entries, wasm, fonts) must be a file that actually
// ships in the tarball. A downstream bundler resolves these specifiers
// literally against the emitted module (Vite/rolldown's
// `vite:worker-import-meta-url` treats the worker entry as a build entry), so a
// dangling target — e.g. a specifier left pointing at a `.ts` source that the
// package build never emits — aborts the consumer build with UNRESOLVED_ENTRY.
// Scan logic (skip absolute URLs, strip `?query`/`#hash`) lives in
// `dist-url-targets.ts` with its own unit tests.
const urlTargets = scanDistUrlTargets(jsContents, installedDist);
record(
  "assets: new URL(..., import.meta.url) targets exist in dist",
  urlTargets.dangling.length === 0,
  urlTargets.dangling.length === 0
    ? `${urlTargets.total} URL target(s) resolve inside dist`
    : `missing target(s): ${urlTargets.dangling.join("; ")}`,
);

if (target === "docx-core") {
  const missingAttribution = ["LICENSE", "NOTICE.md"].filter(
    (file) => !existsSync(path.join(installedDir, file)),
  );
  record(
    "attribution: license and notice ship in the tarball",
    missingAttribution.length === 0,
    missingAttribution.length === 0
      ? "LICENSE and NOTICE.md present"
      : `missing: ${missingAttribution.join(", ")}`,
  );
}

// --- Check 5 (react only): messages subpath declaration is self-contained ---
if (target === "react") {
  const dtsPath = path.join(installedDist, "i18n", "messages.d.ts");
  if (!existsSync(dtsPath)) {
    record(
      "messages: dist/i18n/messages.d.ts present",
      false,
      "missing from tarball",
    );
  } else {
    const dts = await readFile(dtsPath, "utf-8");
    // React delegates locale data to core. A local
    // `./messages/*.json` import in the published declaration is unresolvable
    // for a TS consumer of `@stll/folio-react/messages`.
    const jsonImports =
      dts.match(/["'][^"']*messages\/[^"']*\.json["']/gu) ?? [];
    // The i18n surface now lives in `@stll/folio-core`; the react subpath either
    // declares the names itself or re-exports them wholesale from core (which
    // the clean room installs, so `export * from "@stll/folio-core/i18n/messages"`
    // resolves for a consumer). The runtime and tsc checks above already exercise
    // `getFolioMessages` / `FolioMessages` through this re-export; here we just
    // guard that the declaration exposes the surface with no source-JSON import.
    const declaresNames =
      dts.includes("FolioMessages") && dts.includes("getFolioMessages");
    const reexportsCore =
      /export\s*\*\s*from\s*["']@stll\/folio-core\/i18n\/messages["']/u.test(
        dts,
      );
    const declaresSurface = declaresNames || reexportsCore;
    const ok = jsonImports.length === 0 && declaresSurface;
    const detail = ok
      ? "getFolioMessages / FolioMessages surface exposed; no source-JSON import"
      : [
          jsonImports.length > 0 &&
            `imports source JSON: ${jsonImports.join(", ")}`,
          !declaresSurface &&
            "neither declares nor re-exports FolioMessages / getFolioMessages",
        ]
          .filter(Boolean)
          .join("; ");
    record("messages: .d.ts free of source-JSON imports", ok, detail);
  }
}

// --- Summary ----------------------------------------------------------------
await rm(packDir, { recursive: true, force: true });
await rm(docxCorePackDir, { recursive: true, force: true });
await rm(utf8BoundariesPackDir, { recursive: true, force: true });
await rm(fontsPackDir, { recursive: true, force: true });
await rm(corePackDir, { recursive: true, force: true });
await rm(vuePackDir, { recursive: true, force: true });
await rm(consumerDir, { recursive: true, force: true });

const failed = results.filter((r) => !r.ok);
console.log(
  `\n${failed.length === 0 ? "✓" : "✗"} ${pkgName}: ${results.length - failed.length}/${results.length} checks passed`,
);
if (failed.length > 0) {
  process.exit(1);
}
