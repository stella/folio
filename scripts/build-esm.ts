import { panic } from "better-result";
import { readFileSync, unlinkSync, writeFileSync } from "node:fs";
import path from "node:path";

import { moduleReferences, parseSourceModule } from "./lib/oxc-ast";
import { canonicalizeModuleImports } from "./lib/stable-relative-import-order";

const target = process.argv[2];
if (target !== "browser" && target !== "node")
  panic("Expected browser or node as the ESM build target");

const manifest = await Bun.file("package.json").json();
const mirrored = manifest.exports["./*"] === "./src/*.ts";
if (mirrored && manifest.sideEffects !== false)
  panic("Canonical import order requires a side-effect-free package");
const entries = mirrored
  ? [...new Bun.Glob("src/**/*.ts").scanSync()]
      .filter(
        (file) =>
          !file.endsWith(".test.ts") &&
          !file.includes("/__tests__/") &&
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
await Bun.build({
  entrypoints: [...entries, ...bin],
  external: Object.keys(manifest.imports ?? {}),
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
                const relative = specifier.replace(/\.js$/u, "");
                if (
                  !sources.has(
                    path.resolve(path.dirname(importer), relative + ".ts"),
                  )
                )
                  panic(`Unpublished import ${specifier} from ${importer}`);
                return { path: relative + ".js", external: true };
              },
            );
          },
        },
      ]
    : [],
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

if (mirrored) {
  for (const file of new Bun.Glob("dist/**/*.{js,d.ts}").scanSync()) {
    const code = readFileSync(file, "utf8");
    const { program } = parseSourceModule(file, code);
    const canonical = canonicalizeModuleImports(code, program.body);
    if (code !== canonical) writeFileSync(file, canonical);
  }
}

// prepare-publish uses the original sources for the aot condition.
for (const file of new Bun.Glob("dist/**/*.aot.ts").scanSync())
  unlinkSync(file);
