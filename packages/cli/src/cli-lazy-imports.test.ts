import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

const CLI_SRC = import.meta.dir;
const AGENTS_SRC = path.resolve(CLI_SRC, "../../agents/src");

const transpiler = new Bun.Transpiler({ loader: "ts" });

/**
 * Runtime static `import` specifiers of one TypeScript module (excludes
 * `import type` and dynamic `import()`).
 */
const staticValueImportsOf = (filePath: string): string[] =>
  transpiler
    .scanImports(readFileSync(filePath, "utf8"))
    .filter(({ kind }) => kind === "import-statement")
    .map(({ path: specifier }) => specifier);

describe("CLI read-path lazy import boundaries", () => {
  test("cli.ts defers heavy command executors to dynamic imports", () => {
    const imports = staticValueImportsOf(path.join(CLI_SRC, "cli.ts"));
    const forbidden = [
      "./mcp",
      "./preview-commands",
      "./execute-write",
      "./execute-read",
      "./save",
      "./fill-image",
      "./provenance",
      "./roots",
    ];
    for (const specifier of forbidden) {
      expect(imports).not.toContain(specifier);
    }
  });

  test("registry.ts imports schema constants without pulling command implementations", () => {
    const imports = staticValueImportsOf(path.join(CLI_SRC, "registry.ts"));
    const forbidden = [
      "./fill-template",
      "./document-properties",
      "./numbering",
      "./placeholders",
      "./sanitize",
    ];
    for (const specifier of forbidden) {
      expect(imports).not.toContain(specifier);
    }
  });

  test("execute-read.ts defers compare, package-rewrite, and document-pass", () => {
    const imports = staticValueImportsOf(path.join(CLI_SRC, "execute-read.ts"));
    const forbidden = [
      "@stll/folio-agents/compare",
      "./package-rewrite",
      "./document-pass",
    ];
    for (const specifier of forbidden) {
      expect(imports).not.toContain(specifier);
    }
  });

  test("document.ts avoids the @stll/folio-core/server barrel and defers ensureParaIds", () => {
    const imports = staticValueImportsOf(path.join(CLI_SRC, "document.ts"));
    expect(imports).not.toContain("@stll/folio-core/server");
    expect(imports).not.toContain("@stll/folio-core/docx/ensureParaIds");
  });

  test("@stll/folio-agents read-path modules avoid the @stll/folio-core/server barrel", () => {
    const files = [
      "tools.ts",
      "operation-schema.ts",
      "suggest-changes-options.ts",
      "parse.ts",
      "execute.ts",
    ];
    for (const file of files) {
      const imports = staticValueImportsOf(path.join(AGENTS_SRC, file));
      expect(imports, file).not.toContain("@stll/folio-core/server");
    }
  });
});
