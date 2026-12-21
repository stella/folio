/**
 * A document is the fold of its settled batches: each batch settles its cuts
 * at its own end, so two batches' operations joined into one list settle once
 * where they settle twice. Several batches apply in turn through
 * `foldBatches` (sequencing/foldBatches.ts) or `applyDocumentBatches`
 * (apply.ts), and a canonical commit carries its batches as they are.
 *
 * Reported in the sequencing layer and in the canonical session, controller
 * and AI-edit code that hands batches on: flat-mapping batches' `ops` into
 * one list, spreading a batch's `ops` member, and spreading the `ops` of a
 * batch a function receives (`({ ops }) => list.push(...ops)`). A run of
 * inverses reads `inverse`, not `ops`, and stays allowed: inverses of
 * consecutive batches undo them as one batch.
 */
type AstNode = Record<string, unknown> & { type: string; parent?: unknown };
type RuleContext = {
  filename: string;
  report: (descriptor: { node: unknown; messageId: "joinedBatches" }) => void;
};

const isNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof value.type === "string";

const OPS = "ops";

/** The sequencing layer and the canonical code that hands batches on. */
const SCOPES = [
  "packages/docx-core/src/ops/sequencing/",
  "packages/core/src/canonical/",
  "packages/core/src/controller/",
  "packages/core/src/ai-edits/",
];

const FUNCTIONS = new Set([
  "ArrowFunctionExpression",
  "FunctionExpression",
  "FunctionDeclaration",
]);

/** Whether `pattern` binds `ops` from an object: `({ ops })`, `({ ops: ops })`. */
const bindsOps = (pattern: unknown): boolean =>
  isNode(pattern) &&
  pattern.type === "ObjectPattern" &&
  Array.isArray(pattern.properties) &&
  pattern.properties.some(
    (property: unknown) =>
      isNode(property) &&
      property.type === "Property" &&
      isNode(property.value) &&
      property.value.type === "Identifier" &&
      property.value.name === OPS,
  );

/** Whether the nearest function around `node` takes a batch's `ops` apart. */
const receivesBatchOps = (node: AstNode): boolean => {
  let current: unknown = node.parent;
  while (isNode(current) && !FUNCTIONS.has(current.type))
    current = current.parent;
  return (
    isNode(current) &&
    Array.isArray(current.params) &&
    current.params.some(bindsOps)
  );
};

const readsOps = (node: unknown): boolean => {
  if (!isNode(node)) return false;
  if (node.type === "ChainExpression") return readsOps(node.expression);
  if (node.type === "Identifier") return node.name === OPS;
  return (
    node.type === "MemberExpression" &&
    node.computed !== true &&
    isNode(node.property) &&
    node.property.type === "Identifier" &&
    node.property.name === OPS
  );
};

/** `list.flatMap((batch) => batch.ops)` or `list.flatMap(({ ops }) => ops)`. */
const flatMapsOps = (node: AstNode): boolean => {
  const { callee } = node;
  if (
    !isNode(callee) ||
    callee.type !== "MemberExpression" ||
    !isNode(callee.property) ||
    callee.property.type !== "Identifier" ||
    callee.property.name !== "flatMap"
  )
    return false;
  const mapper = Array.isArray(node.arguments) ? node.arguments[0] : undefined;
  return (
    isNode(mapper) &&
    mapper.type === "ArrowFunctionExpression" &&
    readsOps(mapper.body)
  );
};

export default {
  meta: { name: "folio-batch-boundaries" },
  rules: {
    "batches-fold-in-turn": {
      meta: {
        type: "problem",
        messages: {
          joinedBatches:
            "Apply several batches in turn (foldBatches, applyDocumentBatches) or hand them on as batches: each settles at its own end. Only a run of inverses is one batch.",
        },
      },
      create(context: RuleContext) {
        const filename = context.filename.replaceAll("\\", "/");
        if (
          !SCOPES.some((scope) => filename.includes(scope)) ||
          filename.includes("/__tests__/") ||
          filename.endsWith(".test.ts")
        )
          return {};
        return {
          CallExpression: (node: unknown) => {
            if (isNode(node) && flatMapsOps(node))
              context.report({ node, messageId: "joinedBatches" });
          },
          // `...batch.ops`, or `...ops` of a batch the function received; a
          // bare `ops` list of the function's own copies one batch.
          SpreadElement: (node: unknown) => {
            if (
              isNode(node) &&
              isNode(node.argument) &&
              readsOps(node.argument) &&
              (node.argument.type !== "Identifier" || receivesBatchOps(node))
            )
              context.report({ node, messageId: "joinedBatches" });
          },
        };
      },
    },
  },
};
