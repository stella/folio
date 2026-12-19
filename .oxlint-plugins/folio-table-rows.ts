// A table row's height and the row above it are sized in one place each.
//
// Measurement sizes every row against the unbroken table; pagination sizes a
// continuation's opening row again, once, for the row its page shows above it
// (`tableFragmentOpening`), and records it on the fragment. Every fragment
// reader (both painters, hit testing, selection, field placement) takes the
// rows from `tableFragmentMeasure` and the row above from
// `tablePlacedRowAbove`. Sizing the opening row anywhere else, or reading the
// unbroken table's row above in a fragment reader, lets that reader's row
// geometry drift from the fragment's height.
//
// Flagged outside the owners:
//   tableFragmentOpening({ ... })
//   tableRowAboveInFlow(rowIndex)

type AstNode = Record<string, unknown> & { type: string };

type MessageId = "openingOutsidePagination" | "inFlowRowAbove";

type RuleContext = {
  filename: string;
  report: (descriptor: { node: unknown; messageId: MessageId }) => void;
};

const OWNERS = {
  tableFragmentOpening: {
    messageId: "openingOutsidePagination",
    files: ["packages/core/src/layout-engine/tableLayout.ts"],
  },
  tableRowAboveInFlow: {
    messageId: "inFlowRowAbove",
    files: [
      "packages/core/src/layout-engine/measure/measureBlocks.ts",
      "packages/core/src/layout-engine/measure/tableCellGrid.ts",
      "packages/core/src/layout-engine/measure/tableFragmentRows.ts",
      "packages/core/src/layout-engine/measure/tableRowHeight.ts",
      "packages/core/src/layout-engine/tableRowBreak.ts",
    ],
  },
} as const satisfies Record<
  string,
  { messageId: MessageId; files: readonly string[] }
>;

const isAstNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof value.type === "string";

const ownedCallee = (
  node: AstNode,
): (typeof OWNERS)[keyof typeof OWNERS] | undefined => {
  const callee = node["callee"];
  if (!isAstNode(callee) || callee.type !== "Identifier") {
    return undefined;
  }
  const name = callee["name"];
  return name === "tableFragmentOpening" || name === "tableRowAboveInFlow"
    ? OWNERS[name]
    : undefined;
};

const isTestFile = (filename: string): boolean =>
  /\.test\.tsx?$/u.test(filename);

export default {
  meta: { name: "folio-table-rows" },
  rules: {
    "row-height-owners": {
      meta: {
        type: "problem",
        messages: {
          openingOutsidePagination:
            "Only pagination (layout-engine/tableLayout.ts) sizes a continuation's opening row; " +
            "read it from the fragment through tableFragmentMeasure(fragment, measure).",
          inFlowRowAbove:
            "A table fragment reader takes the row above from " +
            "tablePlacedRowAbove(tableFragmentMeasure(fragment, measure), rowIndex), " +
            "not the unbroken table's tableRowAboveInFlow(rowIndex).",
        },
      },
      create(context: RuleContext) {
        const filename = context.filename.replaceAll("\\", "/");
        if (isTestFile(filename)) {
          return {};
        }
        return {
          CallExpression: (node: unknown) => {
            if (!isAstNode(node)) {
              return;
            }
            const owner = ownedCallee(node);
            if (
              owner &&
              !owner.files.some((file) => filename.endsWith(`/${file}`))
            ) {
              context.report({ node, messageId: owner.messageId });
            }
          },
        };
      },
    },
  },
};
