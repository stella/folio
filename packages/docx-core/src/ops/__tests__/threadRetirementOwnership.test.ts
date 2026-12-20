/**
 * An edit retires comment threads only through `retireThreads` in
 * `comments.ts`, which takes each thread whole (root, replies, every anchor,
 * the comments-part entries); the deletion drops the links and controls
 * that empties (`withoutAnchors`). Outside the owner, no operation module
 * builds a comment deletion of its own, so no path can retire part of a
 * thread.
 */
import { Glob } from "bun";
import { expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import {
  type Node,
  parseSourceModule,
  walkAst,
} from "../../../../../scripts/lib/oxc-ast";

const OWNER = "comments.ts";
const OP_TYPE = "DELETE_COMMENT";
const OP_LITERAL = "deleteComment";

/** Type assertions and parentheses around a value leave the value. */
const unwrapped = (node: Node): Node =>
  node.type === "TSAsExpression" ||
  node.type === "TSSatisfiesExpression" ||
  node.type === "TSNonNullExpression" ||
  node.type === "ParenthesizedExpression"
    ? unwrapped(node.expression)
    : node;

const namesDeletion = (node: Node): boolean =>
  (node.type === "MemberExpression" &&
    !node.computed &&
    node.property.type === "Identifier" &&
    node.property.name === OP_TYPE) ||
  (node.type === "Literal" && node.value === OP_LITERAL);

/** Each comment deletion a module builds around the owner. */
const bypasses = (fileName: string, source: string): string[] => {
  const { program } = parseSourceModule(fileName, source);
  const found: string[] = [];
  walkAst(program, (node) => {
    if (
      node.type === "Property" &&
      !node.computed &&
      node.key.type === "Identifier" &&
      node.key.name === "type" &&
      namesDeletion(unwrapped(node.value))
    )
      found.push(`${fileName}:${node.start}: builds a comment deletion`);
  });
  return found;
};

test("the thread retirement guard sees each comment deletion built", () => {
  for (const source of [
    'const op = { type: DOCUMENT_OP_TYPES.DELETE_COMMENT, id, scope: "thread" };',
    'ops.push({ type: "deleteComment", id, scope: "thread" });',
    "const retire = { id, type: DOCUMENT_OP_TYPES.DELETE_COMMENT } as const;",
    'ops.push({ type: "deleteComment" as const, id, scope: "thread" });',
    "ops.push({ type: DOCUMENT_OP_TYPES.DELETE_COMMENT satisfies string, id });",
    "ops.push({ type: (DOCUMENT_OP_TYPES.DELETE_COMMENT), id });",
  ])
    expect(bypasses("fixture.ts", source)).toHaveLength(1);
  for (const source of [
    "switch (op.type) { case DOCUMENT_OP_TYPES.DELETE_COMMENT: break; }",
    "const retired = retireThreads({ document, ids, applyOps });",
    'const schema = { type: literal("deleteComment") };',
  ])
    expect(bypasses("fixture.ts", source)).toEqual([]);
});

test("every comment thread an operation retires goes through its owner", () => {
  const directory = path.join(import.meta.dir, "..");
  const files = [
    ...new Glob("**/*.ts").scanSync({ cwd: directory, onlyFiles: true }),
  ].filter(
    (file) =>
      file !== OWNER &&
      !file.includes("__tests__/") &&
      !file.endsWith(".test.ts"),
  );
  expect(files).toContain("editorIntent.ts");
  expect(files).toContain("resolve.ts");
  expect(
    files.flatMap((file) =>
      bypasses(file, readFileSync(path.join(directory, file), "utf8")),
    ),
  ).toEqual([]);
});
