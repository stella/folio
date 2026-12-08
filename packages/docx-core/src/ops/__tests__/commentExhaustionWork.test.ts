import { expect, spyOn, test } from "bun:test";

import type { Document, Paragraph } from "../../model/document";
import { survivingComments } from "../comments";
import { formatParaId } from "../ids";
import * as leaves from "../leaves";

const WIDTH = 32;

/** One paragraph per clause; the first `commented` carry a range over their words. */
const source = (commented: number): Document => ({
  package: {
    document: {
      content: Array.from({ length: WIDTH }, (_, index): Paragraph => ({
        type: "paragraph",
        paraId: formatParaId(0x10000000 + index),
        content:
          index < commented
            ? [
                { type: "commentRangeStart", id: index },
                { type: "run", content: [{ type: "text", text: "Clause" }] },
                { type: "commentRangeEnd", id: index },
              ]
            : [{ type: "run", content: [{ type: "text", text: "Clause" }] }],
      })),
      comments: Array.from({ length: commented }, (_, id) => ({
        id,
        anchorKind: "range" as const,
        author: "Reader",
        content: [],
      })),
    },
  },
});

/** Leaf walks of the body's paragraphs while every root's exhaustion is read. */
const coverageWork = (document: Document) => {
  const walk = leaves.leafSpans;
  const bodies = new Set<unknown>(
    document.package.document.content.map((block) =>
      block.type === "paragraph" ? block.content : undefined,
    ),
  );
  let walked = 0;
  const spy = spyOn(leaves, "leafSpans").mockImplementation((items) => {
    if (bodies.has(items)) walked += 1;
    return walk(items);
  });
  try {
    expect(survivingComments(document)).toHaveLength(
      document.package.document.comments?.length ?? 0,
    );
    return walked;
  } finally {
    spy.mockRestore();
  }
};

test("exhaustion of every root reads the story's coverage once", () => {
  expect(coverageWork(source(WIDTH))).toBe(coverageWork(source(1)));
});
