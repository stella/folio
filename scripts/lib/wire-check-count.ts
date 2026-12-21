import type { Node } from "./oxc-ast";
import { parseSourceModule, walkAst } from "./oxc-ast";

/** The modules that check sequenced operations and their records on the wire. */
export const WIRE_CHECK_FILES = [
  "packages/docx-core/src/ops/sequencing/envelope.ts",
  "packages/docx-core/src/ops/sequencing/wireRecords.ts",
] as const;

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

const named = (node: Node | null | undefined, name: string): boolean =>
  node?.type === "Identifier" && node.name === name;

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

/** A reference to `boundedJson`, not its declaration or an import of it. */
const isBoundedJsonUse = (node: Node, parent: Node | undefined): boolean => {
  if (!named(node, "boundedJson")) return false;
  switch (parent?.type) {
    case "ImportSpecifier":
    case "ExportSpecifier":
      return false;
    case "VariableDeclarator":
      return parent.id !== node;
    default:
      return true;
  }
};

/** Count what `text` checks without proof; see {@link WireCheckCounts}. */
export const wireCheckCounts = (
  fileName: string,
  text: string,
): WireCheckCounts => {
  let boundedJson = 0;
  let untypedTables = 0;
  walkAst(parseSourceModule(fileName, text).program, (node, ancestors) => {
    if (isBoundedJsonUse(node, ancestors.at(-1))) boundedJson += 1;
    if (
      node.type === "TSSatisfiesExpression" &&
      isUntypedTableType(node.typeAnnotation)
    )
      untypedTables += 1;
    if (
      node.type === "CallExpression" &&
      node.callee.type === "Identifier" &&
      TABLE_BUILDERS.has(node.callee.name) &&
      node.arguments.at(0)?.type === "ObjectExpression" &&
      !provenByAncestor(ancestors)
    )
      untypedTables += 1;
  });
  return { boundedJson, untypedTables };
};
