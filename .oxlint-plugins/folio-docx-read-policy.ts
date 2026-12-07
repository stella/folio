// Every read of a package applies the DOCX archive policy that
// `docx/archiveInflation` owns: its entry, byte and ratio bounds, and the
// ratio exemption for binary parts. `ZipArchive.read` without options applies
// the archive reader's generic defaults instead, which hold a binary part to
// the ratio bound and so refuse a package the parse admitted.

type AstNode = Record<string, unknown> & { type: string };

type RuleContext = {
  report: (descriptor: {
    node: unknown;
    messageId: "genericPackageRead";
  }) => void;
};

const isAstNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof (value as { type: unknown }).type === "string";

const isNamed = (value: unknown, name: string): boolean =>
  isAstNode(value) && value.type === "Identifier" && value.name === name;

const readsWithGenericLimits = (node: AstNode): boolean => {
  const callee = node.callee;
  return (
    isAstNode(callee) &&
    callee.type === "MemberExpression" &&
    isNamed(callee.object, "ZipArchive") &&
    isNamed(callee.property, "read") &&
    Array.isArray(node.arguments) &&
    node.arguments.length < 2
  );
};

export default {
  meta: { name: "folio-docx-read-policy" },
  rules: {
    "read-under-policy": {
      meta: {
        type: "problem",
        messages: {
          genericPackageRead:
            "Read a package with `readDocxZip` from `docx/archiveInflation`, or pass " +
            "`DOCX_ZIP_READ_OPTIONS`. `ZipArchive.read` without options applies " +
            "generic limits that refuse packages the parse admits.",
        },
      },
      create(context: RuleContext) {
        return {
          CallExpression: (node: unknown) => {
            if (isAstNode(node) && readsWithGenericLimits(node)) {
              context.report({ node, messageId: "genericPackageRead" });
            }
          },
        };
      },
    },
  },
};
