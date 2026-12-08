/**
 * An edit of plain words inside the author's own pending insertion goes into
 * that insertion: the replaced words go outright and the insertion stays one
 * revision with its id. The reviewer lists, resolves, saves and reopens the
 * same changes.
 */

import { describe, expect, test } from "bun:test";

import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import { FolioDocxReviewer } from "./headless";

const SESSIONS = [
  "canonical",
] as const satisfies readonly HeadlessReviewerSession[];

const INSERTED = "Agreement supplier buyer.";

const CASES = [
  ["leading", "Agreement", "updated", undefined],
  ["middle", "supplier", "vendor", undefined],
  ["leading", "Agreement", "updated", "Heading2"],
] as const;

type Case = (typeof CASES)[number];

const changes = (reviewer: FolioDocxReviewer) =>
  reviewer.getChanges().map(({ type, author, text, blockId }) => ({
    type,
    author,
    text,
    blockId,
  }));

const build = async (
  session: HeadlessReviewerSession,
  [, find, replace, styleId]: Case,
): Promise<FolioDocxReviewer> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await createDocx(fromMarkdown("# Title\n\nFirst clause.\n\nLast clause.")),
    { author: "AI", session },
  );
  const apply = (operation: Record<string, unknown>) =>
    expect(
      reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: [{ id: String(operation["type"]), ...operation }],
        } as never,
        { undefinedReferences: "refuse" },
      ).skipped,
    ).toEqual([]);
  const first = reviewer
    .getContent()
    .find(({ text }) => text === "First clause.")?.id;
  apply({
    type: "insertAfterBlock",
    blockId: first,
    text: INSERTED,
    ...(styleId && { styleId }),
  });
  const inserted = reviewer
    .getContent()
    .find(({ text }) => text === INSERTED)?.id;
  apply({ type: "replaceInBlock", blockId: inserted, find, replace });
  return reviewer;
};

const reopen = async (
  reviewer: FolioDocxReviewer,
  session: HeadlessReviewerSession,
): Promise<FolioDocxReviewer> =>
  FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), { session });

/** Accept the paragraph's one insertion, which holds the edited words. */
const acceptEditedInsertion = (reviewer: FolioDocxReviewer, edited: string) => {
  const pendingInsertions = () =>
    reviewer.getChanges().filter(({ type }) => type === "insertion");
  const [only, ...rest] = pendingInsertions();
  expect(rest).toEqual([]);
  if (!only) throw new Error("no pending insertion");
  expect(only.text).toBe(edited);
  expect(reviewer.acceptChange(only)).toBe(true);
  expect(pendingInsertions()).toEqual([]);
  expect(reviewer.getContent().some(({ text }) => text === edited)).toBe(true);
  return changes(reviewer);
};

describe.each(SESSIONS)(
  "an edit inside a pending insertion (%s)",
  (session) => {
    test.each(CASES)(
      "replacing its %s words %s with %s (style %s) reads the same after a save",
      async (...entry) => {
        const reviewer = await build(session, entry);
        const before = changes(reviewer);
        expect(changes(await reopen(reviewer, session))).toEqual(before);
      },
    );

    test.each(CASES)(
      "replacing its %s words %s with %s (style %s) gives each change its own id",
      async (...entry) => {
        const reviewer = await build(session, entry);
        for (const current of [reviewer, await reopen(reviewer, session)]) {
          const ids = current.getChanges().map(({ id }) => id);
          expect(new Set(ids).size).toBe(ids.length);
        }
      },
    );

    test.each(CASES)(
      "replacing its %s words %s with %s (style %s) keeps one insertion that accepts whole",
      async (...entry) => {
        const reviewer = await build(session, entry);
        const saved = await reopen(reviewer, session);
        const [, find, replace] = entry;
        const edited = INSERTED.replace(find, replace);
        const live = acceptEditedInsertion(reviewer, edited);
        const reopened = acceptEditedInsertion(saved, edited);
        expect(reopened).toEqual(live);
      },
    );
  },
);
