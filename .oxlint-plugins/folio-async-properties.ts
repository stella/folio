// A property run settles after the call returns. A statement that drops its
// promise lets the test finish first, so a counterexample is never reported
// and the test passes without having checked anything.

type AstNode = Record<string, unknown> & { type: string; parent?: unknown };

type RuleContext = {
  report: (descriptor: {
    node: unknown;
    messageId: "awaitRun" | "droppedCallback";
  }) => void;
};

const FAST_CHECK_RUNNERS = new Set(["assert", "sample", "statistics"]);

const RUNNERS = new Set([
  "assertExamples",
  "assertKnownProperty",
  "assertPinnedProperty",
  "assertProperty",
  "checkCoverageSample",
  "checkExamples",
  "coverageSample",
  "runDetails",
]);

/** Helpers that settle with the async body they are given. */
const ASYNC_BODY_RUNNERS = new Set(["withFakeTextMeasure"]);

/** Callers that ignore the promise their callback returns. */
const DROPS_PROMISE = new Set(["describe", "forEach"]);

const isAstNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof (value as { type: unknown }).type === "string";

const isFunction = (node: AstNode): boolean =>
  node.type === "ArrowFunctionExpression" ||
  node.type === "FunctionExpression" ||
  node.type === "FunctionDeclaration";

const calleeName = (call: AstNode): string | undefined => {
  const { callee } = call;
  if (!isAstNode(callee)) return undefined;
  if (callee.type === "Identifier") return String(callee.name);
  if (callee.type !== "MemberExpression" || !isAstNode(callee.property))
    return undefined;
  return String(callee.property.name);
};

const isPropertyRun = (call: AstNode): boolean => {
  const { callee } = call;
  if (!isAstNode(callee)) return false;
  const name = calleeName(call);
  if (name === undefined) return false;
  if (callee.type === "MemberExpression") {
    return (
      isAstNode(callee.object) &&
      callee.object.name === "fc" &&
      FAST_CHECK_RUNNERS.has(name)
    );
  }
  if (RUNNERS.has(name)) return true;
  if (!ASYNC_BODY_RUNNERS.has(name) || !Array.isArray(call.arguments))
    return false;
  const body: unknown = call.arguments[0];
  return isAstNode(body) && body.async === true;
};

const enclosingFunction = (node: AstNode): AstNode | undefined => {
  let current = node.parent;
  while (isAstNode(current)) {
    if (isFunction(current)) return current;
    current = current.parent;
  }
  return undefined;
};

export default {
  meta: { name: "folio-async-properties" },
  rules: {
    "awaited-runs": {
      meta: {
        type: "problem",
        messages: {
          awaitRun:
            "Await this property run: without `await` the test ends before the run does and passes whatever it finds.",
          droppedCallback:
            "The function around this property run is called by `describe` or `forEach`, which ignore its promise. Use a `test`, or a `for` loop that awaits.",
        },
      },
      create(context: RuleContext) {
        return {
          CallExpression: (node: unknown) => {
            if (!isAstNode(node) || !isPropertyRun(node)) return;
            const { parent } = node;
            if (
              isAstNode(parent) &&
              (parent.type === "ExpressionStatement" ||
                (parent.type === "UnaryExpression" &&
                  parent.operator === "void"))
            ) {
              context.report({ node, messageId: "awaitRun" });
              return;
            }
            const caller = enclosingFunction(node)?.parent;
            if (
              isAstNode(caller) &&
              caller.type === "CallExpression" &&
              DROPS_PROMISE.has(calleeName(caller) ?? "")
            ) {
              context.report({ node, messageId: "droppedCallback" });
            }
          },
        };
      },
    },
  },
};
