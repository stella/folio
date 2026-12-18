// Forbid `list.at(index) ?? panic(...)` in tests.
//
// A test that needs an item reads it with `itemAt(list, index)` from
// `test/itemAt.ts`, which fails the test with the index and the list's length
// when the item is missing. One spelling keeps that failure uniform;
// `scripts/codemod-item-at.ts` rewrites the inline form to it.
//
// Flagged:
//   list.at(0) ?? panic("The list has a first item.")
//   rows.at(-1) ?? panic("...")
//
// Also flagged: `list["at"](0)`, parenthesised and optional-chain forms.
//
// Not flagged:
//   itemAt(list, 0)
//   list.at(...indexes) ?? panic("...")
//   list.at(0) ?? fallback
//   list.at(0)

type AstNode = Record<string, unknown> & { type: string };

type RuleContext = {
  report: (descriptor: { node: unknown; messageId: "inlineItemAt" }) => void;
};

const isAstNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof value.type === "string";

// Parentheses, and the `ChainExpression` an optional link wraps a read in.
const unwrap = (node: unknown): unknown =>
  isAstNode(node) &&
  (node.type === "ParenthesizedExpression" || node.type === "ChainExpression")
    ? unwrap(node["expression"])
    : node;

// `list.at` and `list["at"]` name the same method.
const namesAt = (member: AstNode): boolean => {
  const property = member["property"];
  if (!isAstNode(property)) return false;
  return member["computed"] === true
    ? property.type === "Literal" && property["value"] === "at"
    : property.type === "Identifier" && property["name"] === "at";
};

/** The parts of a `list.at(index) ?? panic(...)` expression. */
export type InlineItemAt = {
  readonly list: AstNode;
  readonly index: AstNode;
};

/**
 * The list and index of a `list.at(index) ?? panic(...)` expression, or
 * `undefined` for any other node. `scripts/codemod-item-at.ts` selects with it.
 */
export const inlineItemAtOf = (node: unknown): InlineItemAt | undefined => {
  if (
    !isAstNode(node) ||
    node.type !== "LogicalExpression" ||
    node["operator"] !== "??"
  ) {
    return undefined;
  }
  const fallback = unwrap(node["right"]);
  if (
    !isAstNode(fallback) ||
    fallback.type !== "CallExpression" ||
    !isAstNode(fallback["callee"]) ||
    fallback["callee"].type !== "Identifier" ||
    fallback["callee"]["name"] !== "panic"
  ) {
    return undefined;
  }
  const read = unwrap(node["left"]);
  if (!isAstNode(read) || read.type !== "CallExpression") {
    return undefined;
  }
  const callee = unwrap(read["callee"]);
  const args = read["arguments"];
  if (
    !isAstNode(callee) ||
    callee.type !== "MemberExpression" ||
    !namesAt(callee) ||
    !Array.isArray(args) ||
    args.length !== 1
  ) {
    return undefined;
  }
  const list = callee["object"];
  const index: unknown = args.at(0);
  // `list.at(...indexes)` is not a single index `itemAt` can take.
  return isAstNode(list) && isAstNode(index) && index.type !== "SpreadElement"
    ? { list, index }
    : undefined;
};

export default {
  meta: { name: "folio-item-at" },
  rules: {
    "no-inline-item-at": {
      meta: {
        type: "suggestion",
        messages: {
          inlineItemAt:
            "Read an item a test expects with `itemAt(list, index)` from " +
            "`test/itemAt.ts`, which fails with the index and the list's " +
            "length, instead of `list.at(index) ?? panic(...)`. " +
            "`bun scripts/codemod-item-at.ts` rewrites it.",
        },
      },
      create(context: RuleContext) {
        return {
          LogicalExpression: (node: unknown) => {
            if (inlineItemAtOf(node) !== undefined) {
              context.report({ node, messageId: "inlineItemAt" });
            }
          },
        };
      },
    },
  },
};
