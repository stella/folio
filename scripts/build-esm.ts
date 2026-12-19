import { panic } from "better-result";
import { readFileSync, unlinkSync } from "node:fs";
import path from "node:path";

import { moduleReferences, parseSourceModule } from "./lib/oxc-ast";

const target = process.argv[2];
if (target !== "browser" && target !== "node")
  panic("Expected browser or node as the ESM build target");

const manifest = await Bun.file("package.json").json();
const entries = Object.values(manifest.exports).filter(
  (entry): entry is string =>
    typeof entry === "string" && entry.endsWith(".ts"),
);
const bin = Object.values(manifest.bin ?? {}).filter(
  (entry): entry is string => typeof entry === "string",
);
await Bun.build({
  entrypoints: [...entries, ...bin],
  external: Object.keys(manifest.imports ?? {}),
  root: "src",
  outdir: "dist",
  target,
  packages: "external",
  splitting: true,
  dts: true,
});

// Bun emits declarations for every implementation module. Consumers need
// only the graph rooted at the package exports, including type-only edges.
const declarations = new Set(
  entries.map((entry) =>
    path.resolve(
      "dist",
      path.relative("src", entry).replace(/\.ts$/u, ".d.ts"),
    ),
  ),
);
for (const file of declarations) {
  const { program } = parseSourceModule(file, readFileSync(file, "utf8"));
  for (const { specifier } of moduleReferences(program)) {
    if (!specifier.startsWith(".")) continue;
    const relative = specifier.replace(/\.js$/u, ".d.ts");
    declarations.add(path.resolve(path.dirname(file), relative));
  }
}
for (const file of new Bun.Glob("dist/**/*.d.ts").scanSync()) {
  if (!declarations.has(path.resolve(file))) unlinkSync(file);
}

// prepare-publish uses the original sources for the aot condition.
for (const file of new Bun.Glob("dist/**/*.aot.ts").scanSync())
  unlinkSync(file);
