import { panic } from "better-result";
import { existsSync, readFileSync, unlinkSync } from "node:fs";
import path from "node:path";

import { moduleReferences, parseSourceModule } from "./oxc-ast";

/** The declaration a build emits for a module under `src/`. */
export const emittedDeclaration = (source: string): string =>
  path.join("dist", path.relative("src", source).replace(/\.tsx?$/u, ".d.ts"));

/** Bun names emitted modules in full; Vite leaves the extension or index out. */
const referencedDeclaration = (file: string, specifier: string): string => {
  const base = path.resolve(path.dirname(file), specifier);
  const candidates = specifier.endsWith(".js")
    ? [base.replace(/\.js$/u, ".d.ts")]
    : [`${base}.d.ts`, path.join(base, "index.d.ts")];
  return (
    candidates.find((candidate) => existsSync(candidate)) ??
    panic(`${file} refers to ${specifier}, which has no declaration`)
  );
};

/** Keep only the declarations that the package's public ones reach. */
export function pruneDeclarations(roots: readonly string[]) {
  // The builds emit declarations for every implementation module. Consumers
  // need only the graph rooted at the package exports, including type-only edges.
  const declarations = new Set(roots.map((root) => path.resolve(root)));
  for (const file of declarations) {
    const { program } = parseSourceModule(file, readFileSync(file, "utf8"));
    for (const { specifier } of moduleReferences(program)) {
      if (!specifier.startsWith(".")) continue;
      declarations.add(referencedDeclaration(file, specifier));
    }
  }
  for (const file of new Bun.Glob("dist/**/*.d.ts").scanSync()) {
    if (!declarations.has(path.resolve(file))) unlinkSync(file);
  }

  // prepare-publish uses the original sources for the aot condition.
  for (const file of new Bun.Glob("dist/**/*.aot.ts").scanSync())
    unlinkSync(file);
}
