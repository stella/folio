import type { Node } from "./oxc-ast";
import { parseSourceModule, walkAst } from "./oxc-ast";

export const WIRE_DIRECTORY = "packages/docx-core/src/ops/sequencing";
export const isWireSource = (file: string): boolean =>
  file.startsWith(WIRE_DIRECTORY + "/") &&
  file.endsWith(".ts") &&
  !file.endsWith(".test.ts") &&
  !file.includes("/__tests__/");

/**
 * How much of a module's wire checking proves nothing about the model:
 * `boundedJson` fields, which accept any value, and validator tables not
 * typed as `ModelFields`, whose fields need not prove their model type.
 */
export type WireCheckCounts = {
  readonly boundedJson: number;
  readonly untypedTables: number;
};

/** Table types whose fields are plain validators rather than checks. */
const UNTYPED_TABLE_TYPES = new Set([
  "RecordFields",
  "Kinds",
  "OperationFields",
]);
/** Calls that build a validator from a table literal. */
const TABLE_BUILDERS = new Set(["object", "properties", "kinded"]);

const typeName = (node: Node): string | undefined =>
  node.type === "TSTypeReference" && node.typeName.type === "Identifier"
    ? node.typeName.name
    : undefined;

/** `RecordFields<…>`, `Kinds<…>`, `OperationFields<…>` or `Record<…, Validator>`. */
const isUntypedTableType = (node: Node): boolean => {
  const name = typeName(node);
  if (name === undefined || node.type !== "TSTypeReference") return false;
  if (UNTYPED_TABLE_TYPES.has(name)) return true;
  const value = node.typeArguments?.params.at(1);
  return (
    name === "Record" && value !== undefined && typeName(value) === "Validator"
  );
};

/** Types whose `satisfies` proves every table beneath it in the expression. */
const PROVING_TYPES = new Set(["Check", "ModelFields"]);

/** Nodes past which a `satisfies` no longer speaks for the table. */
const EXPRESSION_BOUNDARIES = new Set([
  "ArrowFunctionExpression",
  "FunctionExpression",
  "FunctionDeclaration",
  "VariableDeclarator",
]);

/**
 * Whether a `satisfies Check<…>` or `satisfies ModelFields<…>` in the same
 * expression proves the table built at the end of `ancestors`.
 */
const provenByAncestor = (ancestors: readonly Node[]): boolean => {
  for (let index = ancestors.length - 1; index >= 0; index -= 1) {
    const ancestor = ancestors[index];
    if (ancestor === undefined || EXPRESSION_BOUNDARIES.has(ancestor.type))
      return false;
    if (ancestor.type === "TSSatisfiesExpression") {
      const name = typeName(ancestor.typeAnnotation);
      if (name !== undefined && PROVING_TYPES.has(name)) return true;
    }
  }
  return false;
};

/** Resolve direct bindings without following calls or evaluating expressions. */
const bindingsIn = (program: Node) => {
  const aliases = new Map<string, string>();
  const proven = new Set<string>();
  walkAst(program, (node) => {
    if (
      node.type === "ImportDeclaration" &&
      /(?:^|\/)wireRecords(?:\.[jt]s)?$/u.test(node.source.value) &&
      node.specifiers.some(
        (specifier) => specifier.type === "ImportNamespaceSpecifier",
      )
    )
      throw new Error("Use named imports from wireRecords");
    if (node.type === "ImportSpecifier" && node.imported.type === "Identifier")
      aliases.set(node.local.name, node.imported.name);
    if (node.type !== "VariableDeclarator" || node.id.type !== "Identifier")
      return;
    let init = node.init;
    while (
      init?.type === "TSAsExpression" ||
      init?.type === "ParenthesizedExpression"
    )
      init = init.expression;
    if (init?.type === "Identifier") aliases.set(node.id.name, init.name);
    if (init?.type === "TSSatisfiesExpression" && provenByAncestor([init]))
      proven.add(node.id.name);
  });
  const resolve = (name: string) => {
    if (!aliases.has(name)) return name;
    const seen = new Set<string>();
    let current = name;
    while (!seen.has(current)) {
      seen.add(current);
      const next = aliases.get(current);
      if (next === undefined) break;
      current = next;
    }
    return current;
  };
  return { resolve, proven };
};

/** Count what `text` checks without proof; see {@link WireCheckCounts}. */
export const wireCheckCounts = (
  fileName: string,
  text: string,
): WireCheckCounts => {
  let boundedJson = 0;
  let untypedTables = 0;
  const { program } = parseSourceModule(fileName, text);
  const { resolve, proven } = bindingsIn(program);
  walkAst(program, (node, ancestors) => {
    const parent = ancestors.at(-1);
    if (
      node.type === "Identifier" &&
      resolve(node.name) === "boundedJson" &&
      parent?.type !== "ImportSpecifier" &&
      parent?.type !== "ExportSpecifier" &&
      parent?.type !== "VariableDeclarator" &&
      !(parent?.type === "Property" && parent.key === node && !parent.computed)
    )
      boundedJson += 1;
    if (
      node.type === "TSSatisfiesExpression" &&
      isUntypedTableType(node.typeAnnotation)
    )
      untypedTables += 1;
    if (
      node.type !== "CallExpression" ||
      node.callee.type !== "Identifier" ||
      !TABLE_BUILDERS.has(resolve(node.callee.name)) ||
      provenByAncestor(ancestors)
    )
      return;
    const table = node.arguments.at(0);
    if (table?.type === "Identifier" && proven.has(resolve(table.name))) return;
    if (
      table?.type === "TSSatisfiesExpression" &&
      (provenByAncestor([table]) || isUntypedTableType(table.typeAnnotation))
    )
      return;
    untypedTables += 1;
  });
  return { boundedJson, untypedTables };
};
