import { panic } from "better-result";
import { expect, test } from "bun:test";

import { itemAt } from "../../../../test/itemAt";
import type { BlockContent, Document } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { BoundControlJournal } from "./boundControlJournal";

const controlShowing = (index: number, text: string): BlockContent => ({
  type: "paragraph",
  paraId: `1000000${String(index)}`,
  content: [
    {
      type: "inlineSdt",
      properties: {
        sdtType: "plainText",
        preserved: {
          children: [
            {
              index: 0,
              xml: '<w:dataBinding w:xpath="/a" w:storeItemID="b"/>',
            },
          ],
        },
      },
      content: [{ type: "run", content: [{ type: "text", text }] }],
    },
  ],
});

/**
 * How many documents an undo reads after `edits` edits and another's one, and
 * when it leaves each control as last changed.
 */
const undoAfterAnothersEdit = (edits: number) => {
  let reads = 0;
  const base = createEmptyDocument();
  const documentOf = (texts: readonly string[]): Document => {
    const held = {
      ...base.package,
      document: {
        ...base.package.document,
        content: texts.map((text, index) => controlShowing(index, text)),
      },
    };
    return Object.defineProperty({ ...base }, "package", {
      get: () => {
        reads += 1;
        return held;
      },
    });
  };
  const journal = new BoundControlJournal();
  const documents = Array.from({ length: edits + 1 }, (_, index) =>
    documentOf(["a".repeat(index + 1), "other"]),
  );
  for (const [index, document] of documents.entries()) {
    const next = documents[index + 1];
    if (next !== undefined) journal.record(document, next, "opened");
  }
  const last = itemAt(documents, edits);
  const crossed = documentOf(["a".repeat(edits + 1), "another's"]);
  journal.record(last, crossed, "remote");
  const undone = documentOf(["a".repeat(edits), "another's"]);
  reads = 0;
  journal.record(crossed, undone, "undo");
  const { records } = journal.capture() ?? panic("Expected changes.");
  return { reads, times: [...records.values()].map(({ at }) => at) };
};

test("an undo after another's edit reads no more documents for a long history", () => {
  const long = undoAfterAnothersEdit(400);
  expect(long.reads).toBe(undoAfterAnothersEdit(4).reads);
  expect(new Set(long.times)).toEqual(new Set([399, 401]));
});

test("a control no edit of the session is left in keeps what another typed", () => {
  const base = createEmptyDocument();
  const showing = (text: string): Document => ({
    ...base,
    package: {
      ...base.package,
      document: {
        ...base.package.document,
        content: [controlShowing(0, text)],
      },
    },
  });
  const [opened, typed, crossed, undone] = [
    showing("alpha"),
    showing("aXlpha"),
    showing("aXlphYa"),
    showing("alphYa"),
  ] as const;
  const journal = new BoundControlJournal();
  journal.record(opened, typed, "opened");
  journal.record(typed, crossed, "remote");
  journal.record(crossed, undone, "undo");
  const { records } = journal.capture() ?? panic("Expected changes.");
  // Counted as another's edit of the text it opened with, so a save writes it.
  expect([...records.values()]).toMatchObject([
    { base: "alpha", at: 2, isTouched: true },
  ]);
});
