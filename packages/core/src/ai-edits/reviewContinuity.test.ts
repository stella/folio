import { expect, test } from "bun:test";

import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import { hyperlink, run } from "../docx/server/build";
import type { Insertion, Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import { FOLIO_BODY_PART } from "./read";
import { reviewContinuity } from "./reviewContinuity";

const insert = (id: number, content: Insertion["content"]): Insertion => ({
  type: "insertion",
  info: { id, author: "A" },
  content,
});

const open = async (...content: Paragraph[]) =>
  FolioDocxReviewer.fromBuffer(
    await createDocx({ package: { document: { content } } }),
  );

const reopen = async (reviewer: FolioDocxReviewer) =>
  FolioDocxReviewer.fromBuffer(await reviewer.toBuffer());

for (const decision of ["accept", "reject"] as const) {
  test(`a bulk ${decision} reports surviving identities across a paragraph join`, async () => {
    const reviewer = await open(
      {
        type: "paragraph",
        paraId: "10000001",
        content: [insert(2, [run("same")]), run(" and ")],
        pPrMark: {
          kind: decision === "accept" ? "del" : "ins",
          info: { id: 5, author: "B" },
        },
      },
      {
        type: "paragraph",
        paraId: "10000002",
        content: [insert(6, [run("same")]), run(" "), insert(7, [run("rest")])],
      },
    );
    const initial = reviewer.getChanges();
    const result = reviewer.resolveChanges([5, 7, 5], decision);
    expect(result.status).toBe("resolved");
    if (result.status !== "resolved") return;
    expect(result.absorbedBlocks).toEqual([
      { blockId: "10000001", survivorBlockId: "10000002" },
    ]);
    expect(result.changes.map(({ before }) => before)).toEqual(initial);
    const remaining = result.changes.flatMap(({ after }) => after ?? []);
    expect(remaining.map(({ id, blockId }) => [id, blockId])).toEqual([
      [2, "10000002"],
      [6, "10000002"],
    ]);
    expect((await reopen(reviewer)).getChanges()).toEqual(remaining);
  });

  test(`a bulk ${decision} checks every target before changing the document`, async () => {
    const reviewer = await open({
      type: "paragraph",
      paraId: "10000001",
      content: [insert(1, [run("added")]), run("rest")],
    });
    const initial = reviewer.getChanges();
    for (const ids of [[], [1, 99], [99, 1]]) {
      expect(reviewer.resolveChanges(ids, decision)).toEqual({
        status: "refused",
        reason: "missing",
      });
      expect(reviewer.getChanges()).toEqual(initial);
    }
    expect((await reopen(reviewer)).getChanges()).toEqual(initial);
    expect(reviewer.resolveChanges([1], decision).status).toBe("resolved");
    expect((await reopen(reviewer)).getChanges()).toEqual([]);
  });
}

test("deciding a nested deletion keeps the identity of the shortened insertion", async () => {
  const reviewer = await open({
    type: "paragraph",
    paraId: "10000001",
    content: [
      insert(3, [
        run("one"),
        {
          type: "deletion",
          info: { id: 4, author: "B" },
          content: [run("two")],
        },
        run("three"),
      ]),
    ],
  });
  const result = reviewer.resolveChanges([4], "accept");
  expect(result).toMatchObject({
    status: "resolved",
    changes: [
      {
        before: { id: 3, text: "onetwothree" },
        after: { id: 3, text: "onethree" },
      },
      { before: { id: 4 }, after: null },
    ],
  });
  expect((await reopen(reviewer)).getChanges()).toMatchObject([
    { id: 3, text: "onethree" },
  ]);
});

test("naming a folded member resolves the entire displayed change", async () => {
  const reviewer = await open({
    type: "paragraph",
    paraId: "10000001",
    content: [
      insert(3, [run("one")]),
      insert(4, [hyperlink({ text: "two", href: "https://example.test/" })]),
    ],
  });
  expect(reviewer.getChanges()).toMatchObject([{ id: 3, text: "onetwo" }]);
  expect(reviewer.resolveChanges([4], "accept")).toMatchObject({
    status: "resolved",
    changes: [{ before: { id: 3 }, after: null }],
  });
  expect((await reopen(reviewer)).getChanges()).toEqual([]);
});

test("a successor can change display id but cannot split, merge, or borrow another revision's text", () => {
  const group = (id: number, ...rest: number[]) => ({
    ids: [id, ...rest],
    change: {
      id,
      type: "insertion" as const,
      author: "A",
      date: null,
      text: "same",
      blockId: null,
      part: FOLIO_BODY_PART,
    },
  });
  const targets = new Set<number>();
  const one = group(1),
    two = group(2),
    both = group(1, 2);
  expect(reviewContinuity([both], [two], targets)).toEqual([
    { before: both.change, after: two.change },
  ]);
  for (const [before, after] of [
    [[one, two], [both]],
    [[both], [one, two]],
    [[one], [two]],
    [[one, group(1)], [one]],
  ] as const)
    expect(reviewContinuity([...before], [...after], targets)).toBeNull();
});

test("a pending suggestion stays staged when included in a batch", async () => {
  const reviewer = await open({
    type: "paragraph",
    paraId: "10000001",
    content: [insert(3, [run("one")]), run(" rest")],
  });
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "suggested",
      operations: [
        {
          id: "extra",
          type: "insertAfterBlock",
          blockId: "10000001",
          text: "added",
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  const initial = reviewer.getChanges();
  expect(initial.length).toBeGreaterThan(1);
  expect(
    reviewer.resolveChanges(
      initial.map(({ id }) => id),
      "reject",
    ),
  ).toEqual({ status: "refused", reason: "suggestion" });
  expect(reviewer.getChanges()).toEqual(initial);
});
