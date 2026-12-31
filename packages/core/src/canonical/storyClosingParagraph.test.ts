/**
 * Which stories the session closes with a paragraph: one whose last
 * paragraph or table, read through content controls and custom XML, is a
 * table, or one with neither. A control or wrapper holding neither, at any
 * depth, is passed over, so the block before it decides.
 */
import { expect, spyOn, test } from "bun:test";

import type { BlockContent, Document } from "../types/document";
import { normalizeCanonicalSource } from "./canonicalSourceNormalization";

const paragraph = (paraId: string): BlockContent => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text: paraId }] }],
});
const control = (content: BlockContent[]): BlockContent => ({
  type: "blockSdt",
  properties: { sdtType: "richText" },
  content,
});
const table: BlockContent = {
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [{ type: "tableCell", content: [paragraph("20000001")] }],
    },
  ],
};

const closes = (content: BlockContent[]): boolean => {
  const document: Document = { package: { document: { content } } };
  return normalizeCanonicalSource(document).normalized.some(
    ({ story, minted }) => story === "main" && minted.length > 0,
  );
};

test.each([
  ["a paragraph", [paragraph("10000001")], false],
  [
    "a paragraph, then an empty control",
    [paragraph("10000001"), control([])],
    false,
  ],
  [
    "a paragraph, then a control holding an empty control",
    [paragraph("10000001"), control([control([])])],
    false,
  ],
  ["a table", [paragraph("10000001"), table], true],
  [
    "a control holding a table",
    [paragraph("10000001"), control([control([table])])],
    true,
  ],
  ["a table, then an empty control", [table, control([control([])])], true],
  ["nothing but an empty control", [control([])], true],
] as const)(
  "a story ending in %s is closed: %p",
  (_name, content, expected) => {
    expect(closes([...content])).toBe(expected);
  },
);

const box = (paraId: string, content: BlockContent[] = []): BlockContent => ({
  type: "paragraph",
  paraId,
  content: [
    {
      type: "run",
      content: [
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "textBox",
            size: { width: 1000, height: 500 },
            textBody: { content },
          },
        },
      ],
    },
  ],
});

const boxBody = (block: BlockContent | undefined) => {
  const run = block?.type === "paragraph" ? block.content[0] : undefined;
  const item = run?.type === "run" ? run.content[0] : undefined;
  if (item?.type !== "shape" || !item.shape.textBody)
    throw new Error("Missing box");
  return item.shape.textBody.content;
};

test("a closing paragraph in an outer box leaves every inner address in place", () => {
  const content = [
    paragraph("00000001"),
    box("10000002", [box("10000003", [table]), table]),
    box("10000004"),
  ];
  const { document, normalized } = normalizeCanonicalSource({
    package: {
      document: { content, sections: [{ properties: {}, content }] },
      headers: new Map([
        [
          "h",
          { type: "header", hdrFtrType: "default", content: [box("30000001")] },
        ],
      ]),
      footers: new Map([
        [
          "f",
          { type: "footer", hdrFtrType: "default", content: [box("30000002")] },
        ],
      ]),
      footnotes: [{ type: "footnote", id: 1, content: [box("30000003")] }],
      endnotes: [{ type: "endnote", id: 2, content: [box("30000004")] }],
    },
  });
  expect(normalized.map((x) => x.minted)).toEqual([
    ["00000002", "00000003", "00000004"],
    ["00000005"],
    ["00000006"],
    ["00000007"],
    ["00000008"],
  ]);
  const body = document.package.document;
  const outer = boxBody(body.content[1]);
  expect(outer.at(-1)).toMatchObject({ paraId: "00000002" });
  expect(boxBody(outer[0]).at(-1)).toMatchObject({ paraId: "00000003" });
  expect(boxBody(body.content[2])).toMatchObject([{ paraId: "00000004" }]);
  expect(body.sections?.[0]?.content).toEqual(body.content);
  expect(boxBody(content[1])).toHaveLength(2);
});

test("repeated host ids still name the first box and close it only once", () => {
  const { document, normalized } = normalizeCanonicalSource({
    package: {
      document: {
        content: [box("10000001"), box("10000001"), box("10000002")],
      },
    },
  });
  expect(normalized[0]?.minted).toEqual(["00000001", "00000002"]);
  expect(
    document.package.document.content.map((block) => boxBody(block).length),
  ).toEqual([1, 0, 1]);
});

const openingWork = (count: number) => {
  let visits = 0;
  const content = Array.from({ length: count }, (_, i) => {
    const id = String(10000000 + i * 2);
    const host = box(id, [box(String(10000001 + i * 2)), table]);
    return {
      ...host,
      get paraId() {
        visits++;
        return id;
      },
    };
  });
  // Each candidate is spelled in hexadecimal before the membership check.
  const original = Number.prototype.toString;
  let candidates = 0;
  const spelling = spyOn(Number.prototype, "toString").mockImplementation(
    function (this: number, radix?: number) {
      if (radix === 16) candidates++;
      return original.call(this, radix);
    },
  );
  try {
    const result = normalizeCanonicalSource({
      package: { document: { content } },
    });
    expect(result.normalized[0]?.minted).toHaveLength(2 * count);
    return { visits, candidates };
  } finally {
    spelling.mockRestore();
  }
};

test("opening four times as many nested drawings scales visits and id candidates with the drawing count", () => {
  const small = openingWork(100);
  const large = openingWork(400);
  expect(small.visits).toBeGreaterThan(0);
  expect(small.candidates).toBeGreaterThanOrEqual(200);
  expect(large.visits).toBeLessThanOrEqual(5 * small.visits);
  expect(large.candidates).toBeLessThanOrEqual(5 * small.candidates);
});
