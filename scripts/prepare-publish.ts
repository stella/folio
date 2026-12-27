#!/usr/bin/env bun
// Transform a package.json from its in-repo "source" shape to the published
// "dist" shape, in place.
//
// The monorepo consumes these packages from source: `exports` point at
// `./src/*.ts`, so every consumer (Bun, tgo, Vite) resolves source directly
// with no aliases or conditions. The published package must instead expose the
// built artifacts — real `.d.ts` + `.js`, no source — so external consumers do
// not depend on our `.ts` or our bundler resolution.
//
// Run this after `bun run build`, immediately before `bun pm pack` /
// `bun publish`. It rewrites `exports` (deriving each dist target from the
// source path), `main`, `types`, and `files`. Restore the working tree
// afterward (`git checkout -- package.json`) — the publish workflow runs on an
// ephemeral checkout; the bootstrap script restores explicitly.
//
// Dist filenames are resolved against the freshly built `dist/` directory so
// this stays generic across both entry-naming schemes the packages use:
// path-preserving array entries (`./model` -> `./dist/model/document.js`) and
// flat object entries (`@stll/folio`'s `./core` -> `./dist/core.js`). Whichever
// file was actually emitted wins.

import { panic } from "better-result";
import { existsSync } from "node:fs";
import path from "node:path";

type JsEntry = { aot?: string; types: string; import: string; default: string };

const pkgDir =
  process.argv[2] ??
  panic("usage: bun scripts/prepare-publish.ts <package-dir>");

const pkgPath = path.resolve(pkgDir, "package.json");
const pkg = await Bun.file(pkgPath).json();

// Bun's ahead-of-time compiler reads TypeScript source through the `aot`
// condition. A browser-only package has no such consumer: it states
// `"publishConfig": { "source": false }` and ships its built files alone.
const shipsSource = pkg.publishConfig?.source !== false;
if (pkg.publishConfig !== undefined) delete pkg.publishConfig.source;
const aotCondition = (target: string) => (shipsSource ? { aot: target } : {});

// Drop the trailing extension so a base can be re-suffixed with the built one
// (`.js` / `.d.ts` / `.css`). `editor.css` -> `editor`, `model/document.ts` ->
// `model/document`, `core` -> `core`.
const stripExt = (file: string): string =>
  file.slice(0, file.length - path.extname(file).length);

// Candidate dist bases for a source export, most-specific first:
//  - flat: the export subpath's own name (`./core` -> `core`, `.` -> `index`,
//    `./editor.css` -> `editor`)
//  - nested: the source tree mirrored (`./src/model/document.ts` ->
//    `model/document`)
// The first whose built file exists is used.
const distBases = (subpath: string, srcPath: string): string[] => {
  const flat =
    subpath === "." ? "index" : stripExt(subpath.replace(/^\.\//u, ""));
  const nested = stripExt(srcPath.replace(/^\.\/src\//u, ""));
  return flat === nested ? [flat] : [flat, nested];
};

// Resolve a built dist file from candidate bases + an extension, asserting it
// exists so a missing `bun run build` fails loudly rather than shipping a
// dangling export.
const resolveDist = (subpath: string, srcPath: string, ext: string): string => {
  for (const base of distBases(subpath, srcPath)) {
    const rel = `./dist/${base}${ext}`;
    if (existsSync(path.resolve(pkgDir, rel))) {
      return rel;
    }
  }
  return panic(
    `${pkg.name}: no built ${ext} for export "${subpath}" (run \`bun run build\` first)`,
  );
};

/** Exports that name a file to read rather than a module to import. */
const ASSET_EXTENSIONS = new Set([".css", ".wasm"]);

/**
 * A file the package ships as itself, outside `src/` and `dist/` (a
 * stylesheet, a directory of font files, the manifest): its export publishes
 * unchanged. Anything compiled must live under `src/`.
 */
const isPackageAsset = (target: string): boolean =>
  target.startsWith("./") &&
  !/^\.\/(?:src|dist)(?:\/|$)/u.test(target) &&
  !/\.[cm]?tsx?$/u.test(target) &&
  !target.split("/").includes("..");

type ExportTarget = string | JsEntry | null;
const distExports: Record<string, ExportTarget> = {};
/** Top-level files and directories that asset exports name, kept in `files`. */
const assetRoots = new Set<string>();
for (const [subpath, target] of Object.entries(pkg.exports)) {
  // An exact null target blocks a private module that the package's wildcard
  // export would otherwise expose. Keep that exception in the published map.
  if (target === null) {
    distExports[subpath] = null;
    continue;
  }
  if (typeof target === "string" && isPackageAsset(target)) {
    distExports[subpath] = target;
    const root = target.slice(2).split("/")[0] ?? "";
    if (root !== "package.json" && root !== "" && !root.includes("*")) {
      assetRoots.add(root);
    }
    continue;
  }
  if (typeof target !== "string" || !target.startsWith("./src/")) {
    panic(
      `${pkg.name}: expected source export "${subpath}" to be a ./src/* string, got ${JSON.stringify(target)}`,
    );
  }

  // A subpath pattern (`"./*": "./src/*.ts"`) stands in for every built module:
  // map the `./src/` pattern to its `./dist/` JS + declaration counterparts
  // without a per-file existence check (the `*` cannot be globbed against one
  // built artifact). @stll/folio-core exposes its source-mirrored dist this way.
  if (subpath.includes("*")) {
    const base = target
      .replace(/^\.\/src\//u, "./dist/")
      .replace(/\.[cm]?tsx?$/u, "");
    distExports[subpath] = {
      ...aotCondition(target),
      types: `${base}.d.ts`,
      import: `${base}.js`,
      default: `${base}.js`,
    };
    continue;
  }

  // A CSS or WebAssembly asset export publishes as a plain string to the
  // copied dist asset — no `types`, no conditions.
  const ext = path.extname(target);
  if (ASSET_EXTENSIONS.has(ext)) {
    distExports[subpath] = resolveDist(subpath, target, ext);
    continue;
  }

  const jsBase = resolveDist(subpath, target, ".js").replace(/\.js$/u, "");
  distExports[subpath] = {
    ...aotCondition(target),
    types: `${jsBase}.d.ts`,
    import: `${jsBase}.js`,
    // Vue CJS entries require these ESM modules through Node's synchronous loader.
    default: `${jsBase}.js`,
  };
}

// AOT source and emitted JS must resolve the same private imports after packing.
if (pkg.publishConfig?.imports) {
  for (const [key, file] of Object.entries(pkg.publishConfig.imports)) {
    if (
      typeof file !== "string" ||
      !file.startsWith("./dist/") ||
      !existsSync(path.join(pkgDir, file))
    ) {
      panic(`${pkg.name}: missing built module for ${key}`);
    }
  }
  pkg.imports = { ...pkg.imports, ...pkg.publishConfig.imports };
}

const root = distExports["."];
if (typeof root !== "object" || root === null) {
  panic(`${pkg.name}: exports must include a JS "." entry`);
}

// A `bin` entry names its source executable in-repo (`./src/bin.ts`, run by
// Bun); the published package runs the built module, which keeps the source's
// `#!/usr/bin/env node` line.
if (pkg.bin !== undefined) {
  if (typeof pkg.bin !== "object" || pkg.bin === null) {
    panic(`${pkg.name}: expected "bin" to be an object of ./src/*.ts entries`);
  }
  const distBin: Record<string, string> = {};
  for (const [command, target] of Object.entries(pkg.bin)) {
    if (typeof target !== "string" || !target.startsWith("./src/")) {
      panic(`${pkg.name}: expected bin "${command}" to be a ./src/* string`);
    }
    distBin[command] = resolveDist(command, target, ".js");
  }
  pkg.bin = distBin;
}

// Publish runs the build before this rewrite. A second build during pack
// would read the distribution targets in place of its source entry points.
if (pkg.scripts?.prepack === "bun run build") delete pkg.scripts.prepack;
pkg.exports = distExports;
pkg.main = root.import;
pkg.types = root.types;
const sourceFiles = [
  "src",
  // Exclude source assets only when private imports redirect them to dist.
  ...(Object.keys(pkg.publishConfig?.imports ?? {}).some((key) =>
    key.startsWith("#generated/"),
  )
    ? ["!src/generated/**"]
    : []),
  // AOT imports generated TypeScript. Both readers load translations from
  // the exported assets, so the generator inputs and tooling stay in git.
  ...(distExports["./i18n/*.json"] === "./assets/i18n/*.json"
    ? [
        "!src/i18n/messages/*.json",
        "!src/i18n/*.json",
        "!src/i18n/GLOSSARY-NOTES.md",
      ]
    : []),
  "!src/**/*.test.*",
  "!src/**/*.spec.*",
  "!src/**/__tests__/**",
  "!src/**/__fixtures__/**",
  "!src/**/fixtures/**",
  "!src/**/__snapshots__/**",
];
// "skills" ships TanStack Intent agent skills (skills/*/SKILL.md) for packages
// that have them, "src" (minus tests/fixtures/snapshots) backs the `aot` export
// condition for Bun AOT consumers, and "licenses" + "THIRD_PARTY_NOTICES.md"
// ship third-party licences of bundled assets; pack ignores entries that do not
// exist in a given package. Asset exports keep the files they name.
pkg.files = [
  "dist",
  ...(shipsSource ? sourceFiles : []),
  "skills",
  ...assetRoots,
  "README.md",
  "LICENSE",
  "NOTICE.md",
  "licenses",
  "THIRD_PARTY_NOTICES.md",
];

await Bun.write(pkgPath, `${JSON.stringify(pkg, null, 2)}\n`);
console.log(
  `prepared ${pkg.name}@${pkg.version} for publish (exports -> dist)`,
);
