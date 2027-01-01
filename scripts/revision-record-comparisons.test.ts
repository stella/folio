import { Glob } from "bun";
import { expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import { parseSourceModule, walkAst } from "./lib/oxc-ast";

/*
 * Two tracked changes are one only when a recorded cut or their id says so.
 * Every change of one request carries the same author and date, so comparing
 * those never shows it. Each place below compares them for the reason given;
 * a new one gives its own, and none merges two listed changes by it.
 */
const COMPARISONS: Record<string, { count: number; why: string }> = {
  "packages/docx-core/src/ops/resolve.ts": {
    count: 3,
    why: "Finds the pieces of one change at a recorded cut, and the records a note's deletion made with its reference.",
  },
  "packages/docx-core/src/ops/review.ts": {
    count: 1,
    why: "Finds what an edit recorded under its own stamp, and lets a new deletion go on from the one beside it before either is listed apart.",
  },
  "packages/docx-core/src/ops/blockInsertion.ts": {
    count: 1,
    why: "Tells whether an inserted paragraph's break and content were inserted together.",
  },
  "packages/docx-core/src/ops/tableTracking.ts": {
    count: 1,
    why: "Tells whether a cell's last break was added or removed with its row.",
  },
  "packages/docx-core/src/ops/deletionBoundaries.ts": {
    count: 1,
    why: "Groups range markers that one edit inserted; merges no record.",
  },
  "packages/docx-core/src/ops/sequencing/trackedTransform.ts": {
    count: 1,
    why: "Widens a tracked range over what its own stamp already covers.",
  },
  "packages/core/src/docx/paragraphParser.ts": {
    count: 1,
    why: "Joins only pieces already tagged as split around one lifted link.",
  },
  "packages/core/src/docx/server/templatePlan/blocks.ts": {
    count: 1,
    why: "Reads spans for analysis; decides and writes no change.",
  },
  "packages/core/src/ai-edits/read.ts": {
    count: 1,
    why: "Lists the pieces a link or comment boundary parts as one entry, with all their text and ids.",
  },
  "packages/core/src/ai-edits/reviewContinuity.ts": {
    count: 1,
    why: "Checks that one id still names the same change.",
  },
  "packages/core/src/ai-edits/unsupportedChanges.ts": {
    count: 1,
    why: "Lists a change that two representations of one drawing state once; it writes nothing.",
  },
  "packages/core/src/canonical/canonicalPublicOperations.ts": {
    count: 1,
    why: "Finds property changes this request would fold into, to refuse them.",
  },
  "packages/core/src/prosemirror/conversion/fromProseDoc.ts": {
    count: 1,
    why: "Compares whole records, ids included.",
  },
  "packages/core/src/prosemirror/tableRowRevisionOwnership.ts": {
    count: 1,
    why: "Tells whether a row's content was inserted or deleted with the row.",
  },
};

type AstNode = { type: string } & Record<string, unknown>;
const isNode = (value: unknown): value is AstNode =>
  typeof value === "object" && value !== null && "type" in value;

const readsDate = (node: unknown): boolean =>
  isNode(node) &&
  (node.type === "MemberExpression" ||
    node.type === "StaticMemberExpression") &&
  isNode(node["property"]) &&
  node["property"]["name"] === "date";

/** `{ ...record, id: 0 }`: a record with its id left out of a comparison. */
const blanksId = (node: unknown): boolean => {
  if (!isNode(node) || node.type !== "ObjectExpression") return false;
  const properties = node["properties"];
  return (
    Array.isArray(properties) &&
    properties.some(
      (entry) => isNode(entry) && entry.type === "SpreadElement",
    ) &&
    properties.some(
      (entry) =>
        isNode(entry) &&
        isNode(entry["key"]) &&
        entry["key"]["name"] === "id" &&
        isNode(entry["value"]) &&
        entry["value"]["value"] === 0,
    )
  );
};

const recordComparisons = (source: string): number => {
  const { program } = parseSourceModule("source.ts", source);
  let count = 0;
  walkAst(program, (node) => {
    if (
      node.type === "BinaryExpression" &&
      (node.operator === "===" || node.operator === "!==") &&
      readsDate(node.left) &&
      (readsDate(node.right) ||
        (isNode(node.right) &&
          node.right.type === "Identifier" &&
          node.right["name"] === "date"))
    )
      count += 1;
    if (node.type === "CallExpression") {
      const args: unknown = Reflect.get(node, "arguments");
      if (Array.isArray(args) && args.length === 2 && args.every(blanksId))
        count += 1;
    }
  });
  return count;
};

/** The helpers that hold such a comparison, and how often each file asks them. */
const HELPERS = new Set(["carriesStamp", "sameStamp"]);
const HELPER_CALLS: Record<string, number> = {
  "packages/docx-core/src/ops/apply.ts": 1,
  "packages/docx-core/src/ops/noteDeletion.ts": 1,
  "packages/docx-core/src/ops/resolve.ts": 30,
  "packages/docx-core/src/ops/review.ts": 7,
  "packages/docx-core/src/ops/revisionGrouping.ts": 1,
  "packages/docx-core/src/ops/tableTracking.ts": 1,
};

const helperCalls = (source: string): number => {
  const { program } = parseSourceModule("source.ts", source);
  let count = 0;
  walkAst(program, (node) => {
    if (node.type !== "CallExpression") return;
    const callee: unknown = Reflect.get(node, "callee");
    if (isNode(callee) && HELPERS.has(String(callee["name"]))) count += 1;
  });
  return count;
};

test("record comparisons are found by date and by a blanked id", () => {
  expect(recordComparisons("a.info.date === b.info.date")).toBe(1);
  expect(recordComparisons("a.date !== date")).toBe(1);
  expect(
    recordComparisons("equal({ ...a.info, id: 0 }, { ...b.info, id: 0 })"),
  ).toBe(1);
  expect(recordComparisons("a.date === undefined")).toBe(0);
  expect(recordComparisons("a.id === b.id")).toBe(0);
});

test("every comparison of two changes by author and date has its reason", () => {
  const root = path.join(import.meta.dir, "..");
  const found: Record<string, number> = {};
  for (const pkg of ["core", "docx-core"])
    for (const file of new Glob(`packages/${pkg}/src/**/*.ts`).scanSync({
      cwd: root,
      onlyFiles: true,
    })) {
      if (file.includes("__tests__/") || file.endsWith(".test.ts")) continue;
      const source = readFileSync(path.join(root, file), "utf8");
      if (!source.includes("date") && !source.includes("id: 0")) continue;
      const count = recordComparisons(source);
      if (count > 0) found[file] = count;
    }
  expect(found).toEqual(
    Object.fromEntries(
      Object.entries(COMPARISONS).map(([file, { count }]) => [file, count]),
    ),
  );
});

// A new caller of a helper gives its reason beside the call. Keys made of an
// author and a date as text are not seen here; the decisions property is.
test("the helpers comparing two changes are asked only where counted", () => {
  const root = path.join(import.meta.dir, "..");
  const found: Record<string, number> = {};
  for (const file of new Glob("packages/{core,docx-core}/src/**/*.ts").scanSync(
    { cwd: root, onlyFiles: true },
  )) {
    if (file.includes("__tests__/") || file.endsWith(".test.ts")) continue;
    const source = readFileSync(path.join(root, file), "utf8");
    if (![...HELPERS].some((name) => source.includes(name))) continue;
    const count = helperCalls(source);
    if (count > 0) found[file] = count;
  }
  expect(found).toEqual(HELPER_CALLS);
});
