#!/usr/bin/env bun
// Rewrite `list.at(index) ?? panic(...)` in tests to `itemAt(list, index)`
// from `test/itemAt.ts`, which `folio-item-at` requires.
//
// Both read the same item and fail when it is missing; `itemAt` reports the
// index and the list's length instead of a hand-written message. A read whose
// list sits behind an optional link (`a?.list.at(0) ?? panic(...)`) is listed
// for a hand rewrite, since `itemAt` needs the list itself. Running it again
// changes nothing.
//
// Usage: bun scripts/codemod-item-at.ts [--check]

import { panic } from "better-result";
import { Glob } from "bun";
import { readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

import { inlineItemAtOf } from "../.oxlint-plugins/folio-item-at";
import { type Node, nodeText, parseSourceModule, walkAst } from "./lib/oxc-ast";

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const HELPER_MODULE = path.join(REPO_ROOT, "test", "itemAt");
// Keep in step with the `folio-item-at` override in `oxlint.config.ts`.
const PATTERNS = [
  "packages/*/src/**/*.test.{ts,tsx}",
  "packages/*/src/**/__tests__/**/*.{ts,tsx}",
  "packages/*/test/**/*.{ts,tsx}",
  "scripts/**/*.test.{ts,tsx}",
  "test/**/*.{ts,tsx}",
  "tests/**/*.{ts,tsx}",
];
// Copied out as its own package; it cannot import `test/itemAt.ts`.
const COPIED_TREE = "test/consumer-scenarios/";
// The helper itself, and fixtures that must keep the inline form.
const SKIPPED = new Set([
  "test/itemAt.ts",
  "test/__fixtures__/item-at.invalid.ts",
]);

const continuesOptionalChain = (node: Node): boolean => {
  switch (node.type) {
    case "MemberExpression":
      return node.optional || continuesOptionalChain(node.object);
    case "CallExpression":
      return node.optional || continuesOptionalChain(node.callee);
    case "ChainExpression":
      return true;
    case "ParenthesizedExpression":
    case "TSNonNullExpression":
      return continuesOptionalChain(node.expression);
    default:
      return false;
  }
};

type Rewrite = {
  readonly start: number;
  readonly end: number;
  readonly text: string;
};

// The rule hands over generic nodes; every node oxc parses has a span.
const spanOf = (node: Record<string, unknown>) => {
  const { start, end } = node;
  return typeof start === "number" && typeof end === "number"
    ? { start, end }
    : panic("An oxc node has no span.", { type: node["type"] });
};

const importLine = (relative: string): string => {
  const from = path
    .relative(path.dirname(path.join(REPO_ROOT, relative)), HELPER_MODULE)
    .split(path.sep)
    .join("/");
  return `import { itemAt } from "${from.startsWith(".") ? from : `./${from}`}";\n`;
};

// What a rewritten read calls: the file's own value import of the helper (an
// alias included), or `itemAt` once the rewrite adds that import.
type HelperBinding = { readonly local: string; readonly imported: boolean };

const isHelperSource = (directory: string, source: string): boolean => {
  if (!source.startsWith(".")) return false;
  const resolved = path.resolve(directory, source);
  return resolved === HELPER_MODULE || resolved === `${HELPER_MODULE}.ts`;
};

const helperBindingOf = (relative: string, text: string): HelperBinding => {
  const { program } = parseSourceModule(relative, text);
  const directory = path.dirname(path.join(REPO_ROOT, relative));
  const imports = program.body.flatMap((statement) =>
    statement.type === "ImportDeclaration" ? [statement] : [],
  );
  for (const statement of imports) {
    if (
      statement.importKind === "type" ||
      !isHelperSource(directory, statement.source.value)
    ) {
      continue;
    }
    for (const specifier of statement.specifiers) {
      if (
        specifier.type === "ImportSpecifier" &&
        specifier.importKind !== "type" &&
        (specifier.imported.type === "Identifier"
          ? specifier.imported.name
          : specifier.imported.value) === "itemAt"
      ) {
        return { local: specifier.local.name, imported: true };
      }
    }
  }
  // Adding the import must not shadow another `itemAt`.
  const taken = imports.some((statement) =>
    statement.specifiers.some(({ local }) => local.name === "itemAt"),
  );
  return taken
    ? panic(`${relative} binds itemAt to something other than the helper.`)
    : { local: "itemAt", imported: false };
};

// `bindingOf` is read only once a read is found, so a file with nothing to
// rewrite is never inspected.
const rewriteFile = (
  relative: string,
  text: string,
  bindingOf: () => HelperBinding,
) => {
  const { program } = parseSourceModule(relative, text);
  const rewrites: Rewrite[] = [];
  const manual: string[] = [];
  walkAst(program, (node) => {
    const found = inlineItemAtOf(node);
    if (found === undefined) return;
    const { start, end } = node;
    const read = node.type === "LogicalExpression" ? node.left : node;
    if (continuesOptionalChain(read)) {
      manual.push(`${relative}:${String(start)}`);
      return false;
    }
    // Outermost first; a nested read is rewritten on the next pass.
    rewrites.push({
      start,
      end,
      text: `${bindingOf().local}(${nodeText(text, spanOf(found.list))}, ${nodeText(text, spanOf(found.index))})`,
    });
    return false;
  });
  let next = text;
  for (const { start, end, text: replacement } of rewrites.toSorted(
    (a, b) => b.start - a.start,
  )) {
    next = next.slice(0, start) + replacement + next.slice(end);
  }
  return { next, manual, count: rewrites.length };
};

// Drop `panic` from the better-result import once nothing refers to it.
const withoutUnusedPanic = (relative: string, text: string): string => {
  const { program } = parseSourceModule(relative, text);
  const references: Node[] = [];
  walkAst(program, (node) => {
    if (node.type === "ImportDeclaration") return false;
    if (node.type === "Identifier" && node.name === "panic") {
      references.push(node);
    }
    return true;
  });
  if (references.length > 0) return text;
  for (const statement of program.body) {
    if (
      statement.type !== "ImportDeclaration" ||
      statement.source.value !== "better-result"
    ) {
      continue;
    }
    const kept = statement.specifiers.filter(
      (specifier) =>
        specifier.type !== "ImportSpecifier" ||
        specifier.local.name !== "panic",
    );
    if (kept.length === statement.specifiers.length) continue;
    if (kept.some((specifier) => specifier.type !== "ImportSpecifier")) {
      return text;
    }
    const replacement =
      kept.length === 0
        ? ""
        : `import { ${kept.map((specifier) => nodeText(text, specifier)).join(", ")} } from "better-result";`;
    const end =
      kept.length === 0 && text[statement.end] === "\n"
        ? statement.end + 1
        : statement.end;
    return text.slice(0, statement.start) + replacement + text.slice(end);
  }
  return text;
};

// After the line the last import ends on.
const withImport = (relative: string, text: string): string => {
  const { program } = parseSourceModule(relative, text);
  const last = program.body.findLast(
    (statement) => statement.type === "ImportDeclaration",
  );
  if (last === undefined) return importLine(relative) + text;
  const lineEnd = text.indexOf("\n", last.end);
  return lineEnd === -1
    ? `${text}\n${importLine(relative)}`
    : text.slice(0, lineEnd + 1) +
        importLine(relative) +
        text.slice(lineEnd + 1);
};

const check = process.argv.includes("--check");
let total = 0;
const manual: string[] = [];
for (const pattern of PATTERNS) {
  for (const relative of new Glob(pattern).scanSync({ cwd: REPO_ROOT })) {
    if (
      SKIPPED.has(relative) ||
      relative.startsWith(COPIED_TREE) ||
      relative.includes("/node_modules/")
    ) {
      continue;
    }
    const file = path.join(REPO_ROOT, relative);
    const original = readFileSync(file, "utf8");
    if (!original.includes("panic(")) continue;
    let binding: HelperBinding | undefined;
    const bindingOf = () => (binding ??= helperBindingOf(relative, original));
    let text = original;
    for (;;) {
      const pass = rewriteFile(relative, text, bindingOf);
      total += pass.count;
      if (pass.count === 0) {
        manual.push(...pass.manual);
        break;
      }
      text = pass.next;
    }
    if (text === original) continue;
    if (check) {
      console.log(`would rewrite ${relative}`);
      continue;
    }
    const rewritten = withoutUnusedPanic(relative, text);
    writeFileSync(
      file,
      bindingOf().imported ? rewritten : withImport(relative, rewritten),
    );
  }
}
console.log(`${String(total)} reads ${check ? "to rewrite" : "rewritten"}`);
if (manual.length > 0) {
  console.log(`rewrite by hand:\n${[...new Set(manual)].join("\n")}`);
  process.exitCode = 1;
}
