import { expect, spyOn, test } from "bun:test";

import type { BlockContent, Paragraph } from "../../model/document";
import { spliceItems } from "../listSplice";
import {
  findLastStoryParagraph,
  findStoryParagraph,
} from "../paragraphLocator";

const paragraph = (paraId: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [],
});

const hex = (value: number) =>
  value.toString(16).toUpperCase().padStart(8, "0");

test("typing reads only up to the first match and reuses the unchanged prefix", () => {
  for (const at of [0, 1000, 1999]) {
    const reads = new Set<number>();
    const block = (index: number): Paragraph => ({
      type: "paragraph",
      get paraId() {
        reads.add(index);
        return hex(index);
      },
      content: [],
    });
    let content = Array.from({ length: 2000 }, (_, i) => block(i));
    expect(findStoryParagraph({ content }, hex(at))?.index).toBe(at);
    expect(reads.has(at)).toBe(true);
    expect([...reads].every((index) => index <= at)).toBe(true);
    for (let i = 0; i < 40; i++) {
      const replacement = block(at);
      content = spliceItems({
        items: content,
        start: at,
        count: 1,
        replacement: [replacement],
      });
      reads.clear();
      expect(
        findStoryParagraph({ content }, hex(at).toLowerCase())?.paragraph,
      ).toBe(replacement);
      expect([...reads]).toEqual([at]);
    }
  }
});

test("unqueried splices still stop at the first match", () => {
  const first = paragraph("abc");
  let reads = 0;
  const tail: Paragraph = {
    type: "paragraph",
    get paraId() {
      reads++;
      return "other";
    },
    content: [],
  };
  let content = [first, tail];
  for (let i = 0; i < 2; i++) {
    content = spliceItems({
      items: content,
      start: 1,
      count: 0,
      replacement: [paragraph("new")],
    });
  }
  expect(findStoryParagraph({ content }, "abc")?.paragraph).toBe(first);
  expect(reads).toBe(0);
});

test("a splice cannot hide an earlier match or keep a removed one", () => {
  const first = paragraph("abc");
  const last = paragraph("ABC");
  const content = [paragraph("before"), first, last];
  expect(findStoryParagraph({ content }, "Abc")?.paragraph).toBe(first);
  const earlier = paragraph("AbC");
  const cases = [
    { start: 0, count: 1, replacement: [earlier], expected: earlier },
    { start: 1, count: 0, replacement: [earlier], expected: earlier },
    { start: 1, count: 1, replacement: [], expected: last },
    { start: 1, count: 1, replacement: [paragraph("other")], expected: last },
    { start: 2, count: 1, replacement: [earlier], expected: first },
  ];
  for (const { start, count, replacement, expected } of cases) {
    const next = spliceItems({ items: content, start, count, replacement });
    expect(findStoryParagraph({ content: next }, "abc")?.paragraph).toBe(
      expected,
    );
    expect(findStoryParagraph({ content }, "abc")?.paragraph).toBe(first);
  }
});

test("the first match follows a new path within the same block", () => {
  const first = paragraph("abc");
  const next = paragraph("ABC");
  const wrap = (content: BlockContent[]): BlockContent => ({
    type: "blockCustomXml",
    openingXml: "<w:customXml>",
    closingXml: "</w:customXml>",
    content,
  });
  const content = [paragraph("before"), wrap([first, next])];
  expect(findStoryParagraph({ content }, "ABC")?.paragraph).toBe(first);
  const changed = spliceItems({
    items: content,
    start: 1,
    count: 1,
    replacement: [wrap([paragraph("other"), wrap([next])])],
  });
  const found = findStoryParagraph({ content: changed }, "abc");
  expect(found?.paragraph).toBe(next);
  expect(found?.list).toEqual([
    { kind: "blockCustomXml", block: 1 },
    { kind: "blockCustomXml", block: 1 },
  ]);
  expect(findStoryParagraph({ content }, "ABC")?.paragraph).toBe(first);
});

test.each([
  ["dense", (index: number) => hex(index)],
  ["sparse", (index: number) => hex(Math.imul(index, 0x9e3779b9) >>> 0)],
] as const)(
  "settling a %s index copies a bounded number of real keys",
  (_distribution, id) => {
    for (const width of [2048, 8192]) {
      const target = paragraph(id(0));
      const nextTarget = paragraph(id(0));
      const last = paragraph(id(width - 1));
      let content = Array.from({ length: width }, (_, index) =>
        paragraph(id(index)),
      );
      content[0] = target;
      content[width - 1] = last;
      const source = { content };
      // Seed only the original index. Copies must derive it on first lookup.
      expect(findLastStoryParagraph(source, id(0))?.paragraph).toBe(target);
      expect(findStoryParagraph(source, id(0))?.paragraph).toBe(target);
      for (let index = 1; index < 32; index += 1) {
        const replacement = index % 2 === 0 ? target : nextTarget;
        content = content.toSpliced(0, 1, replacement);
        expect(findStoryParagraph({ content }, id(0))?.paragraph).toBe(
          replacement,
        );
      }
      content = content.toSpliced(0, 1);
      const writes = spyOn(Map.prototype, "set");
      let copied = 0;
      let missing;
      try {
        missing = findStoryParagraph({ content }, id(0));
        copied = writes.mock.calls.length;
      } finally {
        writes.mockRestore();
      }
      expect(missing).toBeUndefined();
      expect(copied).toBeGreaterThan(0);
      expect(copied).toBeLessThanOrEqual(4 * 256 + 16);
      expect(findStoryParagraph({ content }, id(width - 1))?.paragraph).toBe(
        last,
      );
      expect(findStoryParagraph(source, id(0))?.paragraph).toBe(target);
    }
  },
);

test("non-hex names keep case folding, first occurrence and removals across settlement", () => {
  const first = paragraph("not-hex");
  const second = paragraph("NOT-HEX");
  const unrelated = paragraph("other");
  const hexName = paragraph("00000001");
  const suffixedName = paragraph("00000001\n");
  const source = { content: [first, second, unrelated, hexName, suffixedName] };
  expect(findLastStoryParagraph(source, "Not-Hex")?.paragraph).toBe(second);
  expect(findStoryParagraph(source, "Not-Hex")?.paragraph).toBe(first);
  let content = source.content.toSpliced(0, 1);
  expect(findStoryParagraph({ content }, "Not-Hex")?.paragraph).toBe(second);
  for (let index = 1; index < 31; index += 1) {
    const changed = paragraph("other");
    content = content.toSpliced(1, 1, changed);
    expect(findStoryParagraph({ content }, "Other")?.paragraph).toBe(changed);
  }
  content = content.toSpliced(0, 1);
  expect(findStoryParagraph({ content }, "Not-Hex")).toBeUndefined();
  expect(findStoryParagraph(source, "Not-Hex")?.paragraph).toBe(first);
  expect(findStoryParagraph({ content }, "00000001")?.paragraph).toBe(hexName);
  expect(findStoryParagraph({ content }, "00000001\n")?.paragraph).toBe(
    suffixedName,
  );
});

test("initial full index on dense plain paragraphs bounds Map.set work", () => {
  for (const width of [2048, 8192]) {
    const target = paragraph(hex(0));
    const last = paragraph(hex(width - 1));
    const content = Array.from({ length: width }, (_, index) =>
      paragraph(hex(index)),
    );
    content[0] = target;
    content[width - 1] = last;
    const source = { content };
    const writes = spyOn(Map.prototype, "set");
    let firstWrites = 0;
    let found;
    try {
      found = findLastStoryParagraph(source, hex(0));
      firstWrites = writes.mock.calls.length;
    } finally {
      writes.mockRestore();
    }
    expect(found?.paragraph).toBe(target);
    expect(firstWrites).toBeGreaterThan(0);
    expect(firstWrites).toBeLessThanOrEqual(
      2 * width + Math.ceil(width / 256) + 8,
    );
    expect(findStoryParagraph(source, hex(width - 1))?.paragraph).toBe(last);
  }
});
