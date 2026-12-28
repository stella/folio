import { panic } from "better-result";
import { readFileSync, unlinkSync, writeFileSync } from "node:fs";
import path from "node:path";

import { parseSourceModule } from "./lib/oxc-ast";
import { publicFiles } from "./lib/packed-exports";
import {
  emittedDeclaration,
  pruneDeclarations,
} from "./lib/prune-declarations";
import { canonicalizeModuleImports } from "./lib/stable-relative-import-order";

const target = process.argv[2];
if (target !== "browser" && target !== "node")
  panic("Expected browser or node as the ESM build target");

const manifest = await Bun.file("package.json").json();
const mirrored = manifest.exports["./*"] === "./src/*.ts";
if (mirrored && manifest.sideEffects !== false)
  panic("Canonical import order requires a side-effect-free package");
const entries = mirrored
  ? [...new Bun.Glob("src/**/*.{ts,tsx}").scanSync()]
      .filter(
        (file) =>
          !/\.(?:test|tear)\.tsx?$/u.test(file) &&
          !/\/(?:__tests__|__fixtures__|fixtures|generated)\//u.test(file) &&
          !file.endsWith(".d.ts"),
      )
      .toSorted()
  : Object.values(manifest.exports).filter(
      (entry): entry is string =>
        typeof entry === "string" && entry.endsWith(".ts"),
    );
const bin = Object.values(manifest.bin ?? {}).filter(
  (entry): entry is string => typeof entry === "string",
);
const sources = new Set(entries.map((entry) => path.resolve(entry)));
const external = Object.keys(manifest.imports ?? {});
if (mirrored) {
  // Bun emits a declaration per source but also prepares typed bundles per
  // entry. One virtual root covers the wildcard tree in a single typed bundle.
  const root = path.resolve("src/__declarations.ts");
  if (sources.has(root))
    panic("Declaration entry collides with a source module");
  const content = entries.map((entry, index) => {
    const specifier =
      "./" + path.relative("src", entry).replace(/\.tsx?$/u, "");
    return `export * as M${index} from ${JSON.stringify(specifier)};`;
  });
  await Bun.build({
    entrypoints: [root],
    files: { [root]: content.join("\n") },
    root: "src",
    outdir: "dist",
    packages: "external",
    target,
    external,
    dts: true,
  });
  unlinkSync("dist/__declarations.js");
}

await Bun.build({
  entrypoints: [...entries, ...bin],
  external,
  root: "src",
  outdir: "dist",
  target,
  packages: "external",
  splitting: !mirrored,
  // Wildcard exports need one file per module. --no-bundle leaves extensionless
  // relative imports that Node cannot load.
  plugins: mirrored
    ? [
        {
          name: "public-modules",
          setup(build) {
            build.onResolve(
              { filter: /^\.{1,2}\// },
              ({ path: specifier, kind, importer }) => {
                if (kind === "entry-point") return undefined;
                // Inline the package's own version in modules that report it.
                if (
                  path.resolve(path.dirname(importer), specifier) ===
                  path.resolve("package.json")
                )
                  return undefined;
                const relative = specifier.replace(/\.js$/u, "");
                for (const candidate of [relative, relative + "/index"]) {
                  const file = path.resolve(path.dirname(importer), candidate);
                  if (sources.has(file + ".ts") || sources.has(file + ".tsx")) {
                    return { path: candidate + ".js", external: true };
                  }
                }
                return panic(
                  `Unpublished import ${specifier} from ${importer}`,
                );
              },
            );
          },
        },
      ]
    : [],
  dts: !mirrored,
});

// A mirrored package builds every module, but its exports keep some private.
pruneDeclarations(
  publicFiles({ exports: manifest.exports, files: entries })
    .filter((file) => /\.tsx?$/u.test(file))
    .map(emittedDeclaration),
);

if (mirrored) {
  for (const file of new Bun.Glob("dist/**/*.{js,d.ts}").scanSync()) {
    const code = readFileSync(file, "utf8");
    const { program } = parseSourceModule(file, code);
    const canonical = canonicalizeModuleImports(code, program.body);
    if (code !== canonical) writeFileSync(file, canonical);
  }
}
