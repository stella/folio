/**
 * A canonical headless reviewer replies to and resolves comments through the
 * session's semantic comment operations.
 *
 * For every comment thread of a document, a reply is added and the thread
 * is resolved, then reopened. The threads read afterwards (author, text,
 * anchored text, resolution and the replies' authors and texts) are the
 * same, live and after a save and a reopen.
 */

import { describe, expect, test } from "bun:test";
import fc from "fast-check";
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";

import { reviewerDocumentArbitrary } from "../../../../test/generators/reviewerDocumentArbitraries";
import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { CanonicalCommentError } from "../canonical/canonicalComments";
import { CanonicalSessionError } from "../canonical/canonicalSession";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import {
  CANONICAL_CONDITION,
  type HeadlessReviewerSession,
} from "../types/canonicalCapabilities";
import type { Document } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const FIXTURES_DIR = path.join(
  import.meta.dir,
  "../docx/__tests__/__fixtures__/corpus",
);

const readFixture = (filename: string): ArrayBuffer => {
  const bytes = readFileSync(path.join(FIXTURES_DIR, filename));
  return bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  );
};

const ingested = async (buffer: ArrayBuffer): Promise<ArrayBuffer> => {
  const prepared = await prepareCanonicalDocxInput(buffer);
  if (prepared.isErr()) throw prepared.error;
  return prepared.value.slice().buffer;
};

const DATE = "2026-01-02T03:04:05Z";

const open = (buffer: ArrayBuffer, session: HeadlessReviewerSession) =>
  FolioDocxReviewer.fromBuffer(buffer.slice(0), {
    author: "Comment Reviewer",
    session,
  });

/** The threads as a reader sees them, without the ids the session mints. */
const threads = (reviewer: FolioDocxReviewer) =>
  reviewer.getComments().map((thread) => ({
    author: thread.author,
    text: thread.text,
    anchoredText: thread.anchoredText,
    blockId: thread.blockId,
    done: thread.done,
    replies: thread.replies.map(({ author, text, date }) => ({
      author,
      text,
      date,
    })),
  }));

/** Reply to every thread, resolve it, and reopen the first one. */
const review = (reviewer: FolioDocxReviewer) => {
  const roots = reviewer.getComments();
  for (const [index, thread] of roots.entries()) {
    const reply = reviewer.replyTo(thread, {
      text: `Reply ${String(index)}`,
      author: "Second Reviewer",
      date: DATE,
    });
    expect(reply).not.toBeNull();
    expect(reviewer.resolveComment(String(thread.id))).toBe(true);
  }
  const first = roots.at(0);
  if (first)
    expect(reviewer.resolveComment(String(first.id), { resolved: false })).toBe(
      true,
    );
  return roots.length;
};

type CommentOutcome =
  "reviewed" | "noThreads" | "sessionRefused" | "commentRefused";

/**
 * The session's typed comment refusal: a thread without a source anchor is
 * preserved read-only.
 */
const isCommentRefusal = (error: unknown): boolean =>
  CanonicalCommentError.is(error) &&
  error.ground.condition === CANONICAL_CONDITION.invalidRequest;

const commentLaws = async (buffer: ArrayBuffer): Promise<CommentOutcome> => {
  let canonical: FolioDocxReviewer;
  try {
    canonical = await open(buffer, "canonical");
  } catch (error) {
    if (CanonicalSessionError.is(error)) return "sessionRefused";
    throw error;
  }
  let reviewed: number;
  try {
    reviewed = review(canonical);
  } catch (error) {
    if (isCommentRefusal(error)) return "commentRefused";
    throw error;
  }
  if (reviewed === 0) return "noThreads";
  const reopened = await open(await canonical.toBuffer(), "canonical");
  expect(threads(reopened)).toEqual(threads(canonical));
  // An unknown comment is neither replied to nor resolved.
  expect(canonical.replyTo(2_147_483_000, { text: "None" })).toBeNull();
  expect(canonical.resolveComment("2147483000")).toBe(false);
  return "reviewed";
};

const packaged = async (document: Document): Promise<ArrayBuffer | null> => {
  try {
    return await ingested(await createDocx(structuredClone(document)));
  } catch {
    return null;
  }
};

const generatedComments = (tally: Map<string, number>) =>
  fc.asyncProperty(reviewerDocumentArbitrary, async (document) => {
    const buffer = await packaged(document);
    const outcome = buffer === null ? "notAPackage" : await commentLaws(buffer);
    tally.set(outcome, (tally.get(outcome) ?? 0) + 1);
  });

const COMMENTED_FIXTURES: string[] = readdirSync(FIXTURES_DIR)
  .filter((name) => name.endsWith(".docx"))
  .filter((name) => /comment/iu.test(name))
  .sort();

const GENERATED_RUNS = 25;
const COVERAGE_RUNS = 25;

describe("a canonical reviewer replies to and resolves comments", () => {
  test("commented corpus fixtures are present", () => {
    expect(COMMENTED_FIXTURES.length).toBeGreaterThan(0);
  });

  test.each(COMMENTED_FIXTURES)(
    "%s: replies and resolution read the same after a save and a reopen",
    async (filename) => {
      expect(await commentLaws(await ingested(readFixture(filename)))).not.toBe(
        "sessionRefused",
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "generated threads read the same after a save and a reopen",
    async () => {
      await assertProperty(generatedComments(new Map()), {
        id: "generated threads read the same after a save and a reopen",
        numRuns: GENERATED_RUNS,
      });
    },
    propertyTestTimeout(120_000),
  );

  test(
    "some generated documents hold threads to review",
    async () => {
      const tally = new Map<string, number>();
      await checkCoverageSample(generatedComments(tally), COVERAGE_RUNS);
      expect(tally.get("reviewed") ?? 0).toBeGreaterThan(0);
    },
    propertyTestTimeout(120_000),
  );
});

test("a tracked replacement keeps the comments on its deleted words and reports those accepting drops", async () => {
  const reviewer = await open(
    await ingested(
      await createDocx(
        fromMarkdown(
          "The Supplier delivers the goods on time.\n\nThe Buyer pays.",
        ),
      ),
    ),
    "canonical",
  );
  const block = reviewer.getContent().at(0);
  if (!block) throw new Error("The fixture has no paragraph");
  for (const quote of ["time", "The"])
    expect(
      reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "direct",
          operations: [
            {
              id: quote,
              type: "commentOnBlock",
              blockId: block.id,
              quote,
              comment: { text: `On ${quote}.` },
            },
          ],
        },
        { undefinedReferences: "refuse" },
      ).applied,
    ).toHaveLength(1);
  const original = threads(reviewer);
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        {
          id: "replace",
          type: "replaceBlock",
          blockId: block.id,
          text: "Invoice delivery payment agreement supplier buyer payment term.",
        },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
  expect(result.applied.at(0)?.retiredCommentIds?.toSorted()).toEqual([0, 1]);
  const pending = await reviewer.toBuffer();
  expect(threads(await open(pending, "canonical"))).toEqual(original);
  const rejected = await open(pending, "canonical");
  expect(rejected.rejectAll().skipped).toEqual([]);
  expect(threads(rejected)).toEqual(original);
  expect(reviewer.acceptAll().skipped).toEqual([]);
  expect(threads(reviewer)).toEqual([]);
});

test("a direct replacement takes the comments on its words, as accepting the tracked one does", async () => {
  const reviewer = await open(
    await ingested(
      await createDocx(
        fromMarkdown(
          "The Supplier delivers the goods on time.\n\nThe Buyer pays.",
        ),
      ),
    ),
    "canonical",
  );
  const block = reviewer.getContent().at(0);
  if (!block) throw new Error("The fixture has no paragraph");
  for (const quote of ["time", "The"])
    expect(
      reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "direct",
          operations: [
            {
              id: quote,
              type: "commentOnBlock",
              blockId: block.id,
              quote,
              comment: { text: `On ${quote}.` },
            },
          ],
        },
        { undefinedReferences: "refuse" },
      ).applied,
    ).toHaveLength(1);
  const original = threads(reviewer);
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "direct",
      operations: [
        {
          id: "replace",
          type: "replaceBlock",
          blockId: block.id,
          text: "Invoice delivery payment agreement supplier buyer payment term.",
        },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
  expect(result.applied).toHaveLength(1);
  expect(threads(reviewer)).toEqual([]);
  expect(threads(await open(await reviewer.toBuffer(), "canonical"))).toEqual(
    [],
  );
  if (result.undoHandle === null)
    throw new Error("The replacement has no undo handle");
  expect(reviewer.undoDocumentOperations(result.undoHandle)).toMatchObject({
    status: "undone",
  });
  expect(threads(reviewer)).toEqual(original);
});

test("a reviewer suggests replacing commented words, keeping the comments until the suggestion is resolved", async () => {
  const reviewer = await open(
    await ingested(
      await createDocx(
        fromMarkdown(
          "The Supplier delivers the goods on time.\n\nThe Buyer pays.",
        ),
      ),
    ),
    "canonical",
  );
  const block = reviewer.getContent().at(0);
  if (!block) throw new Error("The fixture has no paragraph");
  const commentResults = ["time", "The"].map((quote) => {
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          {
            id: quote,
            type: "commentOnBlock",
            blockId: block.id,
            quote,
            comment: { text: `On ${quote}.` },
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(result.applied).toHaveLength(1);
    return result;
  });
  const undoHandle = commentResults.at(-1)?.undoHandle;
  if (undoHandle === undefined || undoHandle === null)
    throw new Error("The comments have no undo handle");
  const before = {
    document: reviewer.toDocument(),
    comments: threads(reviewer),
    records: reviewer.exportPendingSuggestions(),
  };
  const commented = await reviewer.toBuffer();
  const suggest = (target: FolioDocxReviewer) => {
    const suggested = target.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "suggested",
        operations: [
          {
            id: "replace",
            type: "replaceBlock",
            blockId: block.id,
            text: "Invoice delivery payment agreement supplier buyer payment term.",
          },
        ],
      },
      { snapshot: target.snapshot(), undefinedReferences: "refuse" },
    );
    expect(suggested.skipped).toEqual([]);
    expect(suggested.applied).toHaveLength(1);
    return suggested;
  };
  // Rejected, the suggestion gives every comment back on its words.
  const rejected = await open(commented, "canonical");
  suggest(rejected);
  expect(rejected.rejectSuggestion("replace")).toBe(true);
  expect(threads(rejected)).toEqual(before.comments);
  expect(threads(await open(await rejected.toBuffer(), "canonical"))).toEqual(
    before.comments,
  );
  // Accepted, the comments go with the words they covered, as directly.
  const accepted = await open(commented, "canonical");
  suggest(accepted);
  expect(accepted.acceptSuggestion("replace")).toBe(true);
  expect(accepted.acceptAll().skipped).toEqual([]);
  expect(threads(accepted)).toEqual([]);
  expect(threads(await open(await accepted.toBuffer(), "canonical"))).toEqual(
    [],
  );
  const result = suggest(reviewer);
  if (result.undoHandle === null)
    throw new Error("The suggestion has no undo handle");
  expect(reviewer.undoDocumentOperations(result.undoHandle)).toMatchObject({
    status: "undone",
  });
  expect({
    document: reviewer.toDocument(),
    comments: threads(reviewer),
    records: reviewer.exportPendingSuggestions(),
  }).toEqual(before);
  expect(reviewer.undoDocumentOperations(undoHandle)).toMatchObject({
    status: "undone",
  });
  expect(threads(reviewer).map(({ text }) => text)).toEqual(["On time."]);
});
