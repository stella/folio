/**
 * A new comment's markers stand inside the hyperlinks, content controls and
 * wrappers its ends fall in: a comment cuts none of them. It may cut a tracked
 * change.
 */
import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { contentWidth } from "../offsets";
import { allocateCommentAnchorIds } from "../plan";
import { type CommentOp, DOCUMENT_OP_TYPES } from "../types";

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

type Tree =
  | { kind: "text"; text: string }
  | { kind: "hyperlink"; children: readonly Tree[] }
  | { kind: "control"; children: readonly Tree[] }
  | { kind: "wrapper"; children: readonly Tree[] }
  | { kind: "insertion"; children: readonly Tree[] };

/** The content of trees, each control and change with an id of its own. */
const contentOf = (trees: readonly Tree[]): ParagraphContent[] => {
  let id = 100;
  const build = (tree: Tree): ParagraphContent => {
    if (tree.kind === "text") return run(tree.text);
    id += 1;
    const own = id;
    const content = tree.children.map(build);
    switch (tree.kind) {
      case "hyperlink":
        return {
          type: "hyperlink",
          rId: `rId${own}`,
          href: "https://example.org",
          children: content.filter((child) => child.type === "run"),
        };
      case "control":
        return {
          type: "inlineSdt",
          properties: { sdtType: "plainText", id: own },
          content: content.filter((child) => child.type !== "mathEquation"),
        };
      case "wrapper":
        return {
          type: "inlineWrapper",
          kind: "bidi",
          control: "embedding",
          content,
        };
      case "insertion":
        return {
          type: "insertion",
          info: { id: own, author: "A" },
          content: content.filter((child) => child.type !== "mathEquation"),
        };
      default: {
        const unreachable: never = tree;
        return unreachable;
      }
    }
  };
  return trees.map(build);
};

const textArb = fc.record({
  kind: fc.constant("text" as const),
  text: fc.constantFrom("ab", "cde"),
});
const leafContainerArb = fc.record({
  kind: fc.constantFrom("hyperlink", "control", "wrapper", "insertion"),
  children: fc.array(textArb, { minLength: 1, maxLength: 2 }),
});
const containerArb = fc.record({
  kind: fc.constantFrom("control", "wrapper", "insertion"),
  children: fc.array(fc.oneof(textArb, leafContainerArb), {
    minLength: 1,
    maxLength: 3,
  }),
});
const treesArb = fc.array(fc.oneof(textArb, leafContainerArb, containerArb), {
  minLength: 1,
  maxLength: 4,
});

/** The containers a comment keeps whole, outermost first, without their text. */
const containersOf = (value: unknown): unknown[] => {
  if (typeof value !== "object" || value === null) return [];
  if (Array.isArray(value)) return value.flatMap(containersOf);
  const inner = Object.values(value).flatMap(containersOf);
  return "type" in value &&
    typeof value.type === "string" &&
    ["hyperlink", "inlineSdt", "inlineWrapper"].includes(value.type)
    ? [[value.type, inner]]
    : inner;
};

test(
  "a comment on any range cuts no container and undoes exactly",
  async () => {
    await assertProperty(
      fc.property(treesArb, fc.nat(), fc.nat(), (trees, left, right) => {
        const content = contentOf(trees);
        const length = contentWidth(content);
        const [from, to] = [left % (length + 1), right % (length + 1)].toSorted(
          (a, b) => a - b,
        );
        const document: Document = {
          package: {
            document: {
              content: [{ type: "paragraph", paraId: "00000002", content }],
            },
          },
        };
        const at = (offset = 0) =>
          ({
            story: "main",
            blockId: "00000002",
            offset,
          }) as const;
        const create = {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: {
            id: 9,
            author: "B",
            content: [{ type: "paragraph", paraId: "7AAAAAAA", content: [] }],
          },
          anchor: { kind: "range", from: at(from), to: at(to) },
        } satisfies CommentOp;
        const newIds = allocateCommentAnchorIds(document, create);
        if (newIds.isErr()) throw newIds.error;
        const applied = applyDocumentOps(document, [
          { ...create, newIds: newIds.value },
        ]);
        if (applied.isErr()) throw applied.error;
        const [paragraph] = applied.value.document.package.document.content;
        if (paragraph?.type !== "paragraph")
          return panic("The comment kept its paragraph.");
        expect(containersOf(paragraph.content)).toEqual(containersOf(content));
        const undone = applyDocumentOps(
          applied.value.document,
          applied.value.inverse,
        );
        if (undone.isErr()) throw undone.error;
        expect(undone.value.document.package.document.content).toStrictEqual(
          document.package.document.content,
        );
      }),
      { id: "a comment on any range cuts no container and undoes exactly" },
    );
  },
  propertyTestTimeout(60_000),
);
