// Mutation probes for the structure reader's normalisations
// (test/consumer-scenarios/support/oracle-normalisations.ts): what it leaves
// out reads the same, and a seeded defect beside it still differs.
import { expect, test } from "bun:test";

import {
  bookmarkEnd,
  bookmarkStart,
  documentXml,
  freshId,
  paragraph,
  run,
} from "../test/consumer-scenarios/support/structure-fixtures.ts";
import {
  describeMismatches,
  diffStructure,
  structureOf,
} from "../test/consumer-scenarios/support/structure-signature.ts";

const mismatches = (expected: string, actual: string): string =>
  describeMismatches(
    diffStructure(
      structureOf({ document: documentXml(expected) }, "accept"),
      structureOf({ document: documentXml(actual) }, "accept"),
    ),
  );

const bookmarked = (name: string, inner: string, after = "cd"): string => {
  const id = freshId();
  return paragraph({
    content:
      run("ab") +
      bookmarkStart(name, id) +
      run(inner) +
      bookmarkEnd(id) +
      run(after),
  });
};

test("IGNORED_BOOKMARKS leaves _GoBack out and keeps every other bookmark", () => {
  const plain = paragraph({ content: run("ab") + run("xy") + run("cd") });
  expect(mismatches(plain, bookmarked("_GoBack", "xy"))).toBe("");
  // Seeded defects beside an ignored bookmark.
  expect(mismatches(plain, bookmarked("_GoBack", "xz"))).not.toBe("");
  expect(mismatches(plain, bookmarked("_Ref1", "xy"))).not.toBe("");
  expect(
    mismatches(bookmarked("_Ref1", "xy"), bookmarked("_Ref1", "xy", "c")),
  ).not.toBe("");
  expect(
    mismatches(bookmarked("_Ref1", "xy"), bookmarked("_Ref2", "xy")),
  ).not.toBe("");
});

test("TRANSPARENT wrappers leave their content's structure as it is", () => {
  const plain = paragraph({ content: run("ab") + run("cd") });
  for (const tag of ["smartTag", "customXml", "dir", "bdo"]) {
    const wrapped = (text: string) =>
      paragraph({ content: `${run("ab")}<w:${tag}>${run(text)}</w:${tag}>` });
    expect(mismatches(plain, wrapped("cd"))).toBe("");
    // Seeded defects inside a transparent wrapper.
    expect(mismatches(plain, wrapped("c"))).not.toBe("");
    expect(
      mismatches(
        plain,
        paragraph({
          content: `${run("ab")}<w:${tag}>${run("cd")}</w:${tag}>`,
        }) + paragraph({ content: run("extra") }),
      ),
    ).not.toBe("");
  }
});
