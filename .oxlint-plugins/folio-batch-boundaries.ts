/**
 * A document is the fold of its settled batches: each batch settles its cuts
 * at its own end, so two batches' operations joined into one list settle once
 * where they settle twice. Several batches apply in turn through
 * `foldBatches` (sequencing/foldBatches.ts) or `applyDocumentBatches`
 * (apply.ts), and a canonical commit carries its batches as they are.
 *
 * Reported in the sequencing layer and in the canonical session, controller
 * and AI-edit code that hands batches on, wherever batches' `ops` (a member
 * `.ops`, or a name destructured from a batch's `ops` in a function's
 * parameters or a `for...of` over batches) are joined into one list:
 * flat-mapping them (`batches.flatMap((batch) => batch.ops)`, in any mapper
 * form), flattening mapped ones (`batches.map(({ ops }) => ops).flat()`),
 * concatenating them (`first.ops.concat(second.ops)`), spreading them
 * (`[...batch.ops]`, `out.push(...ops)` in a loop over batches), and pushing
 * them one by one in a loop nested in another loop. A run of inverses reads
 * `inverse`, not `ops`, and stays allowed: inverses of consecutive batches
 * undo them as one batch.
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

const LOOPS = new Set([
  "ForOfStatement",
  "ForInStatement",
  "ForStatement",
  "WhileStatement",
  "DoWhileStatement",
]);

/** Expression wrappers that leave the value they wrap. */
const WRAPPERS = new Set([
  "ChainExpression",
  "TSAsExpression",
  "TSNonNullExpression",
  "TSSatisfiesExpression",
  "ParenthesizedExpression",
]);

const unwrapped = (node: unknown): unknown => {
  let current = node;
  while (isNode(current) && WRAPPERS.has(current.type))
    current = current.expression;
  return current;
};

const identifierName = (node: unknown): string | undefined =>
  isNode(node) && node.type === "Identifier" && typeof node.name === "string"
    ? node.name
    : undefined;

/** The names an object pattern binds from `ops`: `{ ops }`, `{ ops: list }`. */
const opsNames = (pattern: unknown): string[] => {
  if (
    !isNode(pattern) ||
    pattern.type !== "ObjectPattern" ||
    !Array.isArray(pattern.properties)
  )
    return [];
  return pattern.properties.flatMap((property: unknown) => {
    if (
      !isNode(property) ||
      property.type !== "Property" ||
      property.computed === true ||
      identifierName(property.key) !== OPS
    )
      return [];
    const value = isNode(property.value) ? property.value : undefined;
    const name =
      value?.type === "AssignmentPattern"
        ? identifierName(value.left)
        : identifierName(value);
    return name === undefined ? [] : [name];
  });
};

/**
 * Whether `node` names a batch's `ops` destructured around it: in the
 * parameters of a function holding it, or in a `for...of` whose body holds it.
 */
const boundToOps = (node: unknown): boolean => {
  const name = identifierName(node);
  if (name === undefined || !isNode(node)) return false;
  let child: unknown = node;
  let current: unknown = node.parent;
  while (isNode(current)) {
    if (
      FUNCTIONS.has(current.type) &&
      Array.isArray(current.params) &&
      current.params.some((param: unknown) => opsNames(param).includes(name))
    )
      return true;
    const { left } = current;
    if (
      current.type === "ForOfStatement" &&
      child === current.body &&
      isNode(left) &&
      left.type === "VariableDeclaration" &&
      Array.isArray(left.declarations) &&
      left.declarations.some(
        (declaration: unknown) =>
          isNode(declaration) && opsNames(declaration.id).includes(name),
      )
    )
      return true;
    child = current;
    current = current.parent;
  }
  return false;
};

/** `batch.ops`, or a name destructured from a batch's `ops`. */
const batchOps = (node: unknown): boolean => {
  const value = unwrapped(node);
  return (
    (isNode(value) &&
      value.type === "MemberExpression" &&
      value.computed !== true &&
      identifierName(value.property) === OPS) ||
    boundToOps(value)
  );
};

/** Whether `node` evaluates to a batch's `ops`: `ops`, `b.ops ?? []`, ... */
const yieldsOps = (node: unknown): boolean => {
  const value = unwrapped(node);
  if (!isNode(value)) return false;
  if (value.type === "LogicalExpression")
    return yieldsOps(value.left) || yieldsOps(value.right);
  if (value.type === "ConditionalExpression")
    return yieldsOps(value.consequent) || yieldsOps(value.alternate);
  return identifierName(value) === OPS || batchOps(value);
};

/** Every node under `node`, not entering nested functions. */
const descendants = function* (node: unknown): Generator<AstNode> {
  if (!isNode(node)) return;
  for (const [key, value] of Object.entries(node)) {
    if (key === "parent") continue;
    for (const child of Array.isArray(value) ? value : [value]) {
      if (!isNode(child)) continue;
      yield child;
      if (!FUNCTIONS.has(child.type)) yield* descendants(child);
    }
  }
};

/** Whether a mapper returns a batch's `ops`, in an expression or a block. */
const returnsOps = (mapper: unknown): boolean => {
  if (
    !isNode(mapper) ||
    (mapper.type !== "ArrowFunctionExpression" &&
      mapper.type !== "FunctionExpression")
  )
    return false;
  const { body } = mapper;
  if (!isNode(body) || body.type !== "BlockStatement") return yieldsOps(body);
  for (const node of descendants(body))
    if (node.type === "ReturnStatement" && yieldsOps(node.argument))
      return true;
  return false;
};

const calledMethod = (node: AstNode): string | undefined => {
  const callee = unwrapped(node.callee);
  return isNode(callee) &&
    callee.type === "MemberExpression" &&
    callee.computed !== true
    ? identifierName(callee.property)
    : undefined;
};

const calleeObject = (node: AstNode): unknown => {
  const callee = unwrapped(node.callee);
  return isNode(callee) ? unwrapped(callee.object) : undefined;
};

const firstArgument = (node: AstNode): unknown =>
  Array.isArray(node.arguments) ? node.arguments[0] : undefined;

/** `batches.map((batch) => batch.ops)`, in any mapper form. */
const mapsOps = (node: unknown): boolean =>
  isNode(node) &&
  node.type === "CallExpression" &&
  calledMethod(node) === "map" &&
  returnsOps(firstArgument(node));

/** A call joining batches' `ops` into one list. */
const joinsOps = (node: AstNode): boolean => {
  switch (calledMethod(node)) {
    case "flatMap":
      return returnsOps(firstArgument(node));
    case "flat":
      return mapsOps(calleeObject(node));
    case "concat":
      return (
        batchOps(calleeObject(node)) ||
        (Array.isArray(node.arguments) &&
          node.arguments.some((argument: unknown) =>
            isNode(argument) && argument.type === "SpreadElement"
              ? mapsOps(unwrapped(argument.argument))
              : batchOps(argument),
          ))
      );
    default:
      return false;
  }
};

/** Whether `node` runs once per item of an enclosing loop or `forEach`. */
const insideLoop = (node: AstNode): boolean => {
  let current: unknown = node.parent;
  while (isNode(current)) {
    if (LOOPS.has(current.type)) return true;
    if (FUNCTIONS.has(current.type)) {
      const call = current.parent;
      return (
        isNode(call) &&
        call.type === "CallExpression" &&
        calledMethod(call) === "forEach"
      );
    }
    current = current.parent;
  }
  return false;
};

/** `for (const op of batch.ops) out.push(op)` nested in another loop. */
const pushesOpsInLoop = (node: AstNode): boolean => {
  if (!batchOps(node.right) || !insideLoop(node)) return false;
  const { left } = node;
  const declared =
    isNode(left) &&
    left.type === "VariableDeclaration" &&
    Array.isArray(left.declarations) &&
    isNode(left.declarations[0])
      ? identifierName(left.declarations[0].id)
      : undefined;
  if (declared === undefined) return false;
  for (const child of descendants(node.body))
    if (
      child.type === "CallExpression" &&
      calledMethod(child) === "push" &&
      Array.isArray(child.arguments) &&
      child.arguments.some(
        (argument: unknown) => identifierName(argument) === declared,
      )
    )
      return true;
  return false;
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
            if (isNode(node) && joinsOps(node))
              context.report({ node, messageId: "joinedBatches" });
          },
          // `...batch.ops`, or `...ops` of a batch destructured around it; a
          // bare `ops` list of the function's own copies one batch.
          SpreadElement: (node: unknown) => {
            if (isNode(node) && batchOps(node.argument))
              context.report({ node, messageId: "joinedBatches" });
          },
          ForOfStatement: (node: unknown) => {
            if (isNode(node) && pushesOpsInLoop(node))
              context.report({ node, messageId: "joinedBatches" });
          },
        };
      },
    },
  },
};
