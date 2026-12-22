// A cell's `w:gridSpan` of 0 covers one column, as an absent one does
// (MS-OI29500 §2.1.130), so a span is read through `gridSpanInColumns` in
// `model/tableGridLimits`. A local `gridSpan ?? 1` reads a stated 0 as 0
// columns and puts the cell's grid out of step with every other reader.

type AstNode = Record<string, unknown> & { type: string };

type RuleContext = {
  report: (descriptor: {
    node: unknown;
    messageId: "localSpanDefault";
  }) => void;
};

const isAstNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof (value as { type: unknown }).type === "string";

const isGridSpanName = (value: unknown): boolean =>
  isAstNode(value) && value.type === "Identifier" && value.name === "gridSpan";

const readsGridSpan = (value: unknown): boolean => {
  if (!isAstNode(value)) return false;
  if (value.type === "ChainExpression") return readsGridSpan(value.expression);
  if (isGridSpanName(value)) return true;
  const property = value.property;
  return (
    value.type === "MemberExpression" &&
    value.computed === false &&
    isAstNode(property) &&
    property.type === "Identifier" &&
    property.name === "gridSpan"
  );
};

export default {
  meta: { name: "folio-grid-span" },
  rules: {
    "read-through-owner": {
      meta: {
        type: "problem",
        messages: {
          localSpanDefault:
            "Read a cell's span with `gridSpanInColumns` from " +
            "`@stll/docx-core/model`. A stated span of 0 covers one column; " +
            "a local default reads it as none.",
        },
      },
      create(context: RuleContext) {
        return {
          LogicalExpression: (node: unknown) => {
            if (
              isAstNode(node) &&
              (node.operator === "??" || node.operator === "||") &&
              readsGridSpan(node.left)
            ) {
              context.report({ node, messageId: "localSpanDefault" });
            }
          },
          ObjectPattern: (node: unknown) => {
            if (!isAstNode(node) || !Array.isArray(node.properties)) return;
            for (const property of node.properties) {
              if (
                isAstNode(property) &&
                property.type === "Property" &&
                property.computed === false &&
                isGridSpanName(property.key) &&
                isAstNode(property.value) &&
                property.value.type === "AssignmentPattern"
              ) {
                context.report({
                  node: property,
                  messageId: "localSpanDefault",
                });
              }
            }
          },
        };
      },
    },
  },
};
