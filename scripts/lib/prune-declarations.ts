import { readFileSync, unlinkSync } from "node:fs";
import path from "node:path";

import { moduleReferences, parseSourceModule } from "./oxc-ast";

export function pruneDeclarations(entries: readonly string[]) {
  // Bun emits declarations for every implementation module. Consumers need
  // only the graph rooted at the package exports, including type-only edges.
  const declarations = new Set(
    entries.map((entry) =>
      path.resolve(
        "dist",
        path.relative("src", entry).replace(/\.tsx?$/u, ".d.ts"),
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
}
