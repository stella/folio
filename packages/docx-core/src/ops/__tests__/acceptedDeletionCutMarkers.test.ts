import { expect, test } from "bun:test";

import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOp } from "../apply";

const piece = (id: number, edge: "start" | "end"): ParagraphContent => ({
  type: "deletion",
  info: { id, author: "A", date: "2026-03-04T05:00:00Z" },
  content: [{ type: "run", content: [{ type: "text", text: "a" }] }],
  resolutionJoins: {
    before: 0,
    after: 2,
    remove: 0,
    deferredRemove: [{ depth: 2, blockers: [1, 2], edge }],
  },
});

const kept = {
  type: "moveToRangeStart",
  id: 1,
  name: "move1",
  author: "A",
  keptCut: { keptFrom: "2026-03-04T05:00:04Z" },
} as const;

const documentWith = (content: ParagraphContent[]): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [
            {
              type: "inlineSdt",
              properties: { sdtType: "richText", id: 9, tag: "clause" },
              content,
            },
          ],
        },
      ],
    },
  },
});

const review = (
  document: Document,
  selection: { revisionIds: number[]; decision: "accept" | "reject" },
): Document => {
  const result = applyDocumentOp(document, {
    type: "resolveRevision",
    story: "main",
    ...selection,
  });
  if (result.isErr()) throw result.error;
  return result.value.document;
};

const marker = { type: "moveToRangeStart", id: 1 };

for (const groups of [[[1, 2]], [[1], [2]], [[2], [1]]])
  test(`accepting split deletions ${JSON.stringify(groups)} returns the retained marker outside their emptied control`, () => {
    const source = documentWith([piece(1, "end"), kept, piece(2, "start")]);
    let resolved = source;
    for (const revisionIds of groups)
      resolved = review(resolved, { revisionIds, decision: "accept" });
    expect(resolved.package.document.content).toMatchObject([
      { content: [marker] },
    ]);
  });

for (const survivor of [1, 2])
  test(`keeping deletion piece ${survivor} retains the control around the marker`, () => {
    const source = documentWith([piece(1, "end"), kept, piece(2, "start")]);
    const decisions = [
      { revisionIds: [3 - survivor], decision: "accept" },
      { revisionIds: [survivor], decision: "reject" },
    ] as const satisfies {
      revisionIds: number[];
      decision: "accept" | "reject";
    }[];
    const text = { type: "run", content: [{ type: "text", text: "a" }] };
    const content = survivor === 1 ? [text, marker] : [marker, text];
    for (const order of [decisions, decisions.toReversed()]) {
      let resolved = source;
      for (const selection of order) resolved = review(resolved, selection);
      expect(resolved.package.document.content).toMatchObject([
        { content: [{ type: "inlineSdt", content }] },
      ]);
    }
  });

test("an authored marker preserves the control when the deletion pieces are accepted", () => {
  const authored = { type: "bookmarkStart", id: 3, name: "bookmark" } as const;
  const source = documentWith([
    piece(1, "end"),
    kept,
    authored,
    piece(2, "start"),
  ]);
  const resolved = review(source, { revisionIds: [1, 2], decision: "accept" });
  expect(resolved.package.document.content).toMatchObject([
    { content: [{ type: "inlineSdt", content: [marker, authored] }] },
  ]);
});
