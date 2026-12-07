// Every read of a package applies the DOCX archive policy the zip module of
// `@stll/docx-core` owns: its entry, byte and ratio bounds, the ratio
// exemption for binary parts, and the repair of a truncated end record. A
// direct `ZipArchive.read` or `ZipArchive.readDirectory` applies other bounds,
// so it admits or refuses packages the parse does not.

type AstNode = Record<string, unknown> & { type: string };

type RuleContext = {
  report: (descriptor: {
    node: unknown;
    messageId: "directPackageRead";
  }) => void;
};

const DIRECT_READS: ReadonlySet<string> = new Set(["read", "readDirectory"]);

const isAstNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof (value as { type: unknown }).type === "string";

const isNamed = (value: unknown, name: string): boolean =>
  isAstNode(value) && value.type === "Identifier" && value.name === name;

const readsArchiveDirectly = (node: AstNode): boolean => {
  const callee = node.callee;
  return (
    isAstNode(callee) &&
    callee.type === "MemberExpression" &&
    isNamed(callee.object, "ZipArchive") &&
    isAstNode(callee.property) &&
    callee.property.type === "Identifier" &&
    typeof callee.property.name === "string" &&
    DIRECT_READS.has(callee.property.name)
  );
};

export default {
  meta: { name: "folio-docx-read-policy" },
  rules: {
    "read-under-policy": {
      meta: {
        type: "problem",
        messages: {
          directPackageRead:
            "Read a package with `readDocxZip`, `readDocxPackage` or " +
            "`readDocxPackageDirectory` from `@stll/docx-core/zip`. They apply " +
            "the DOCX archive policy every reader shares; `ZipArchive.read` " +
            "applies other bounds.",
        },
      },
      create(context: RuleContext) {
        return {
          CallExpression: (node: unknown) => {
            if (isAstNode(node) && readsArchiveDirectly(node)) {
              context.report({ node, messageId: "directPackageRead" });
            }
          },
        };
      },
    },
  },
};
