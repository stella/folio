/**
 * Image class names are read from their registry, never spelled.
 *
 * Hosts and both adapters hit-test rendered images by class. A copy of a name
 * in a painter, an adapter or a test drifts from the registry silently: a
 * selector list that misses a class leaves that kind of image unselectable.
 * Every string or template literal naming one of the registered classes, as a
 * whole class token, is reported outside `imageClassNames.ts`.
 */

import {
  IMAGE_CLASS_NAMES,
  LAYOUT_IMAGE_CLASSES,
} from "../packages/core/src/layout-painter/imageClassNames.ts";

type AstNode = Record<string, unknown> & { type: string };
type RuleContext = {
  report: (descriptor: {
    node: unknown;
    messageId: "imageClassLiteral";
    data: { name: string };
  }) => void;
};

const escape = (value: string): string =>
  value.replaceAll(/[.*+?^${}()|[\]\\]/gu, "\\$&");

const CLASS_TOKENS = [
  ...Object.values(LAYOUT_IMAGE_CLASSES),
  ...Object.values(IMAGE_CLASS_NAMES),
].map((name) => ({
  name,
  pattern: new RegExp(`(?<![\\w-])${escape(name)}(?![\\w-])`, "u"),
}));

const isAstNode = (value: unknown): value is AstNode =>
  typeof value === "object" && value !== null && "type" in value;

const namedClass = (text: string): string | undefined =>
  CLASS_TOKENS.find(({ pattern }) => pattern.test(text))?.name;

/** The text a template chunk evaluates to; its source when an escape is invalid. */
const templateText = (node: AstNode): string | undefined => {
  const value = node["value"];
  if (typeof value !== "object" || value === null) return undefined;
  const cooked = "cooked" in value ? value.cooked : undefined;
  if (typeof cooked === "string") return cooked;
  const raw = "raw" in value ? value.raw : undefined;
  return typeof raw === "string" ? raw : undefined;
};

export default {
  meta: { name: "folio-image-classes" },
  rules: {
    "image-class-owner": {
      meta: {
        type: "problem",
        messages: {
          imageClassLiteral:
            "Read the image class `{{name}}` from LAYOUT_IMAGE_CLASSES or IMAGE_CLASS_NAMES (layout-painter/imageClassNames.ts) instead of spelling it.",
        },
      },
      create(context: RuleContext) {
        const check = (node: AstNode, text: string | undefined): void => {
          if (text === undefined) return;
          const name = namedClass(text);
          if (name !== undefined) {
            context.report({
              node,
              messageId: "imageClassLiteral",
              data: { name },
            });
          }
        };
        return {
          Literal: (node: unknown) => {
            if (isAstNode(node) && typeof node["value"] === "string") {
              check(node, node["value"]);
            }
          },
          TemplateElement: (node: unknown) => {
            if (isAstNode(node)) check(node, templateText(node));
          },
        };
      },
    },
  },
};
