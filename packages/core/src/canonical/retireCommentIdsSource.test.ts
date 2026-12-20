/**
 * Core names comments for a replacement to retire only through
 * `rangeCommentsAnchoredInBlock`, which keeps those whose reference mark the
 * replaced block holds and gives the range that takes them. docx-core
 * refuses a replacement naming any other (`commentsKeepingReferences`), so a
 * second source of ids here would turn edits into refusals. Elsewhere the
 * ids are only passed along.
 */
import { Glob } from "bun";
import { expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import {
  type Node,
  parseSourceModule,
  walkAst,
} from "../../../../scripts/lib/oxc-ast";

const FIELD = "retireCommentIds";
const SOURCE = "rangeCommentsAnchoredInBlock";
const IDS = "commentIds";

const callsSource = (node: Node | null | undefined): boolean =>
  node?.type === "CallExpression" &&
  node.callee.type === "Identifier" &&
  node.callee.name === SOURCE;

const namedMember = (node: Node, name: string): boolean =>
  node.type === "MemberExpression" &&
  !node.computed &&
  node.property.type === "Identifier" &&
  node.property.name === name;

/** Each place a module gives `retireCommentIds` a value from elsewhere. */
const strayIds = (fileName: string, source: string): string[] => {
  const { program } = parseSourceModule(fileName, source);
  // Every value each local name is given; a name holds the source's result
  // only when each of them is a call to it.
  const writes = new Map<string, Node[]>();
  const write = (name: string, value: Node) =>
    writes.set(name, [...(writes.get(name) ?? []), value]);
  walkAst(program, (node) => {
    if (
      node.type === "VariableDeclarator" &&
      node.id.type === "Identifier" &&
      node.init !== null
    )
      write(node.id.name, node.init);
    if (node.type === "AssignmentExpression" && node.left.type === "Identifier")
      write(node.left.name, node.right);
  });
  const fromSource = new Set(
    [...writes]
      .filter(([, values]) =>
        values.every(
          (value) =>
            callsSource(value) ||
            (value.type === "Identifier" && value.name === "undefined"),
        ),
      )
      .map(([name]) => name),
  );
  const sourced = (node: Node): boolean =>
    node.type === "MemberExpression" &&
    namedMember(node, IDS) &&
    (callsSource(node.object) ||
      (node.object.type === "Identifier" && fromSource.has(node.object.name)));
  const passedAlong = (node: Node): boolean =>
    (node.type === "Identifier" && node.name === FIELD) ||
    namedMember(node, FIELD);
  const found: string[] = [];
  walkAst(program, (node) => {
    if (
      node.type === "AssignmentExpression" &&
      (node.left.type === "Identifier"
        ? node.left.name === FIELD
        : namedMember(node.left, FIELD)) &&
      !sourced(node.right)
    )
      found.push(`${fileName}:${node.start}: assigns other ids`);
    if (
      node.type === "VariableDeclarator" &&
      node.id.type === "Identifier" &&
      node.id.name === FIELD &&
      node.init !== null &&
      !sourced(node.init)
    )
      found.push(`${fileName}:${node.start}: starts with other ids`);
    if (
      node.type === "Property" &&
      !node.computed &&
      node.key.type === "Identifier" &&
      node.key.name === FIELD &&
      !sourced(node.value) &&
      !passedAlong(node.value)
    )
      found.push(`${fileName}:${node.start}: names other ids`);
  });
  return found;
};

test("the retirement source guard sees ids from elsewhere", () => {
  for (const source of [
    "retireCommentIds = [1];",
    "operation.retireCommentIds = [1];",
    "const retireCommentIds = opened;",
    "intents.push({ type: 'replaceText', retireCommentIds: [...ids] });",
    `const r = ${SOURCE}(a); const s = other(a); f({ retireCommentIds: s.commentIds });`,
    `let r = ${SOURCE}(a); r = other(a); f({ retireCommentIds: r.commentIds });`,
    `function g() { const r = ${SOURCE}(a); } function h() { const r = other(a); f({ retireCommentIds: r.commentIds }); }`,
  ])
    expect(strayIds("fixture.ts", source)).toHaveLength(1);
  for (const source of [
    `let retirement; retirement = ${SOURCE}(a, b, c, d); if (n) retirement = undefined; f({ retireCommentIds: retirement.commentIds });`,
    `f({ retireCommentIds: ${SOURCE}(a).commentIds });`,
    "f({ ...(retireCommentIds === undefined ? {} : { retireCommentIds }) });",
    "const merged = { retireCommentIds: resolvedOperation.retireCommentIds };",
  ])
    expect(strayIds("fixture.ts", source)).toEqual([]);
});

test("core names comments for retirement only through the reference filter", () => {
  const directory = path.join(import.meta.dir, "..");
  const files = [
    ...new Glob("**/*.ts").scanSync({ cwd: directory, onlyFiles: true }),
  ].filter(
    (file) => !file.endsWith(".test.ts") && !file.includes("__tests__/"),
  );
  expect(files).toContain("canonical/canonicalPublicOperations.ts");
  const found = files.flatMap((file) => {
    const source = readFileSync(path.join(directory, file), "utf8");
    return source.includes(FIELD) ? strayIds(file, source) : [];
  });
  expect(found).toEqual([]);
});
