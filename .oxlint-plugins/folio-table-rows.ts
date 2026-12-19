// A table row's height and the row above it are sized in one place each.
//
// Measurement sizes every row against the unbroken table; pagination sizes a
// the rows a fragment opens cells in again, once, for what its page shows above
// them (`tableFragmentOpening`), and records them on the fragment. Every
// fragment reader (both painters, hit testing, selection, field placement)
// takes the rows from `tableFragmentMeasure` and a cell's row above from
// `tablePlacedCellAbove`. Sizing an opening anywhere else, or reading the
// unbroken table's row above in a fragment reader, lets that reader's row
// geometry drift from the fragment's height.
//
// Flagged outside the owners:
//   tableFragmentOpening({ ... })
//   tableRowsAboveInFlow(rows)

type AstNode = Record<string, unknown> & { type: string };

type MessageId = "openingOutsidePagination" | "inFlowRowAbove";

type RuleContext = {
  filename: string;
  report: (descriptor: { node: unknown; messageId: MessageId }) => void;
};

const OWNERS = {
  tableFragmentOpening: {
    messageId: "openingOutsidePagination",
    files: [
      "packages/core/src/layout-engine/tableLayout.ts",
      "packages/core/src/layout-engine/tableSliceOpening.ts",
    ],
  },
  tableRowsAboveInFlow: {
    messageId: "inFlowRowAbove",
    files: [
      "packages/core/src/layout-engine/measure/measureBlocks.ts",
      "packages/core/src/layout-engine/measure/tableCellGrid.ts",
      "packages/core/src/layout-engine/measure/tableFragmentRows.ts",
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
  return name === "tableFragmentOpening" || name === "tableRowsAboveInFlow"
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
            "Only pagination (layout-engine/tableLayout.ts, tableSliceOpening.ts) sizes a continuation's opening row; " +
            "read it from the fragment through tableFragmentMeasure({ fragment, block, measure }).",
          inFlowRowAbove:
            "A table fragment reader takes the row above from " +
            "tablePlacedCellAbove({ measure: tableFragmentMeasure({ fragment, block, measure }), rowIndex, column }), " +
            "not the unbroken table's tableRowsAboveInFlow(rows).",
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
