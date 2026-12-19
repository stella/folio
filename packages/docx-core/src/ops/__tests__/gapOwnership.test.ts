/**
 * A position that names no `zeroWidthBefore` stands where `gaps.ts` says,
 * by a named default, so every operation and editor intent reading one
 * position agrees on which side of the zero-width leaves there it stands.
 * Outside the owner, no module falls back on its own value for a missing
 * `zeroWidthBefore`, nor imports the insertion default to build one.
 * That holds in `sequencing/` too, which compares gaps without their
 * paragraph through the owner's `compareGapsWithoutParagraph`.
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

const OWNER = "gaps.ts";
const OWNER_MODULE = /^(\.\.?\/)+gaps$/u;
const FIELD = "zeroWidthBefore";
const INSERTION_DEFAULT = "defaultInsertionGap";

const unwrapped = (node: Node): Node => {
  switch (node.type) {
    case "ParenthesizedExpression":
    case "ChainExpression":
    case "TSNonNullExpression":
    case "TSAsExpression":
    case "TSSatisfiesExpression":
      return unwrapped(node.expression);
    default:
      return node;
  }
};

const namesField = (node: Node): boolean => {
  const inner = unwrapped(node);
  if (inner.type === "Identifier") return inner.name === FIELD;
  return (
    inner.type === "MemberExpression" &&
    !inner.computed &&
    inner.property.type === "Identifier" &&
    inner.property.name === FIELD
  );
};

const isUndefined = (node: Node): boolean => {
  const inner = unwrapped(node);
  return inner.type === "Identifier" && inner.name === "undefined";
};

/** Whether a test asks if a position leaves its gap unnamed. */
const asksUnnamed = (node: Node): boolean => {
  const inner = unwrapped(node);
  return (
    inner.type === "BinaryExpression" &&
    ["===", "!==", "==", "!="].includes(inner.operator) &&
    ((namesField(inner.left) && isUndefined(inner.right)) ||
      (isUndefined(inner.left) && namesField(inner.right)))
  );
};

/** The nearest ancestor that is not a parenthesis. */
const parentOf = (ancestors: readonly Node[]): Node | undefined =>
  ancestors.findLast(({ type }) => type !== "ParenthesizedExpression");

/** Each place a module resolves an unnamed gap around the owner. */
const bypasses = (fileName: string, source: string): string[] => {
  const { program } = parseSourceModule(fileName, source);
  const found: string[] = [];
  const report = (node: Node, what: string) =>
    found.push(`${fileName}:${node.start}: ${what}`);
  walkAst(program, (node, ancestors) => {
    switch (node.type) {
      case "LogicalExpression":
        if (
          (node.operator === "??" || node.operator === "||") &&
          namesField(node.left)
        )
          report(node, `${FIELD} ${node.operator}`);
        break;
      case "AssignmentExpression":
        if (
          (node.operator === "??=" || node.operator === "||=") &&
          namesField(node.left)
        )
          report(node, `${FIELD} ${node.operator}`);
        break;
      case "Property":
        if (
          node.key.type === "Identifier" &&
          node.key.name === FIELD &&
          node.value.type === "AssignmentPattern"
        )
          report(node, `${FIELD} default`);
        break;
      case "ConditionalExpression":
        // A conditional spread only copies the field when it is named.
        if (
          asksUnnamed(node.test) &&
          parentOf(ancestors)?.type !== "SpreadElement"
        )
          report(node, `${FIELD} === undefined ?`);
        break;
      case "ImportSpecifier":
        if (
          node.imported.type === "Identifier" &&
          node.imported.name === INSERTION_DEFAULT
        )
          report(node, `imports ${INSERTION_DEFAULT}`);
        break;
      case "ImportDeclaration":
        if (
          OWNER_MODULE.test(node.source.value) &&
          node.specifiers.some(
            ({ type }) => type === "ImportNamespaceSpecifier",
          )
        )
          report(node, `imports ${node.source.value} whole`);
        break;
      default:
        break;
    }
  });
  return found;
};

test("the gap ownership guard sees each way around the owner", () => {
  for (const source of [
    "const gap = at.zeroWidthBefore ?? 0;",
    "const gap = (at.zeroWidthBefore) ?? items.length;",
    "const gap = at?.zeroWidthBefore ?? 0;",
    "const gap = at.zeroWidthBefore || 0;",
    "const { zeroWidthBefore } = at; const gap = zeroWidthBefore ?? 0;",
    'import { defaultInsertionGap } from "./gaps";',
    'import { defaultInsertionGap as own } from "./gaps";',
    'import * as gaps from "./gaps";',
    'import * as gaps from "../gaps";',
    "at.zeroWidthBefore ??= 0;",
    "const { zeroWidthBefore = 0 } = at;",
    "const { zeroWidthBefore: named = 0 } = at;",
    "const gap = at.zeroWidthBefore === undefined ? 0 : at.zeroWidthBefore;",
    "const gap = undefined !== at.zeroWidthBefore ? at.zeroWidthBefore : 0;",
  ])
    expect(bypasses("fixture.ts", source)).toHaveLength(1);
  for (const source of [
    'import { gapOf, ZERO_WIDTH_DEFAULTS } from "./gaps";\nconst gap = gapOf(items, at, ZERO_WIDTH_DEFAULTS.INSERTION);',
    "const named = at.zeroWidthBefore === undefined;",
    "const offset = at.offset ?? 0;",
    'export { defaultInsertionGap } from "./gaps";',
    "const copy = { ...(at.zeroWidthBefore === undefined ? {} : { zeroWidthBefore: at.zeroWidthBefore }) };",
  ])
    expect(bypasses("fixture.ts", source)).toEqual([]);
});

test("every unnamed gap in the operations resolves through its owner", () => {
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
  expect(files).toContain("apply.ts");
  expect(files).toContain("sequencing/points.ts");
  expect(
    files.flatMap((file) =>
      bypasses(file, readFileSync(path.join(directory, file), "utf8")),
    ),
  ).toEqual([]);
});
