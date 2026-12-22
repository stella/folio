// The batch contract's replay oracle (`test/consumer-scenarios/support/
// contract-replay.ts`) checks both engines, so it may share no code with
// either: it imports only the public server entry point, `better-result` and
// Node built-ins. An oracle that reuses an engine's translation, ordering or
// receipts agrees with that engine by construction.
//
// Flagged in the oracle:
//   import { orderBatchOperations } from "@stll/docx-core/ops";
//   import { sequentialGroups } from "./batch-replay-order.ts";
//   import type { Row } from "./oracle.ts";
//
// Not flagged:
//   import { panic } from "better-result";
//   import { type FolioAIBlock } from "@stll/folio-core/server";

type AstNode = Record<string, unknown> & { type: string };
type RuleContext = {
  filename: string;
  report: (descriptor: {
    node: unknown;
    messageId: "nonPublicImport";
    data: { specifier: string };
  }) => void;
};

const isNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof value.type === "string";

const ALLOWED = new Set(["better-result", "@stll/folio-core/server"]);

const allowed = (specifier: string): boolean =>
  ALLOWED.has(specifier) || specifier.startsWith("node:");

const specifierOf = (node: AstNode): string | undefined => {
  const source = node["source"];
  return isNode(source) && typeof source["value"] === "string"
    ? source["value"]
    : undefined;
};

export default {
  meta: { name: "folio-replay-oracle" },
  rules: {
    "public-imports-only": {
      meta: {
        type: "problem",
        messages: {
          nonPublicImport:
            "The replay oracle imports only `@stll/folio-core/server`, `better-result` and Node built-ins, never `{{specifier}}`: code shared with an engine makes the oracle agree with it by construction.",
        },
      },
      create(context: RuleContext) {
        const check = (node: unknown): void => {
          if (!isNode(node)) return;
          const specifier = specifierOf(node);
          if (specifier === undefined || allowed(specifier)) return;
          context.report({
            node,
            messageId: "nonPublicImport",
            data: { specifier },
          });
        };
        return {
          ImportDeclaration: check,
          ExportNamedDeclaration: check,
          ExportAllDeclaration: check,
          ImportExpression: check,
        };
      },
    },
  },
};
