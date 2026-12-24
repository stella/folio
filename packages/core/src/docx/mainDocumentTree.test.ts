import { expect, test } from "bun:test";

import { mainDocumentTree } from "./mainDocumentTree";
import { parseXml } from "./xmlParser";

const TEXT = "<a/>";

test("the tree is handed over once", () => {
  const holder = mainDocumentTree();
  const tree = parseXml(TEXT);
  holder.hold(TEXT, tree);
  expect(holder.take(TEXT)).toBe(tree);
  expect(holder.take(TEXT)).toBeUndefined();
});

test("a tree asked for by another text is let go", () => {
  const holder = mainDocumentTree();
  holder.hold(TEXT, parseXml(TEXT));
  expect(holder.take("<b/>")).toBeUndefined();
  expect(holder.take(TEXT)).toBeUndefined();
});

test("a tree is let go with the text it was read from", () => {
  const holder = mainDocumentTree();
  const tree = parseXml(TEXT);
  holder.hold(TEXT, tree);
  holder.keepOnlyIn(new Map([["part", TEXT]]));
  expect(holder.take(TEXT)).toBe(tree);
  holder.hold(TEXT, tree);
  holder.keepOnlyIn(new Map([["part", "<b/>"]]));
  expect(holder.take(TEXT)).toBeUndefined();
});
