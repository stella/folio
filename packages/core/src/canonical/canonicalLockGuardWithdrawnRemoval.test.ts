/**
 * A locked content control under a pending removal.
 *
 * Proposing the removal of a locked control is judged once taken. Taking the
 * proposal back (undoing it, or rejecting it) leaves the control and its
 * content exactly as they were, so it is no edit of the control either: the
 * undo of a suggestion that deleted a table row holding a locked control was
 * refused as "the change reaches inside a content control".
 */
import { expect, test } from "bun:test";

import type { Document, Paragraph } from "@stll/docx-core/model";

import { lockViolationBetween } from "./canonicalLockGuard";

const run = (text: string) => ({
  type: "run" as const,
  content: [{ type: "text" as const, text }],
});

const control = (text: string) => ({
  type: "inlineSdt" as const,
  properties: { lock: "contentLocked" as const, id: 7 },
  content: [run(text)],
});

const documentOf = (content: Paragraph["content"]): Document => ({
  package: {
    document: {
      content: [{ type: "paragraph", paraId: "00000001", content }],
    },
  },
});

const plain = documentOf([run("Lead "), control("Locked words")]);
const proposedRemoval = documentOf([
  run("Lead "),
  {
    type: "deletion",
    info: { id: 1, author: "Reviewer" },
    content: [control("Locked words")],
  },
]);

test("proposing the removal of a locked control stands as it was", () => {
  expect(lockViolationBetween(plain, proposedRemoval)).toBeNull();
});

test("taking back a proposed removal of a locked control stands as it was", () => {
  expect(lockViolationBetween(proposedRemoval, plain)).toBeNull();
});

test("an edit inside the locked control is still refused", () => {
  expect(
    lockViolationBetween(
      proposedRemoval,
      documentOf([run("Lead "), control("Other words")]),
    ),
  ).toEqual({ lock: "contentLocked", change: "editContent" });
});
