/**
 * The open issues and unfiled findings, each as the smallest public-API
 * scenario that shows it. Open defects run as expected failures; after a fix,
 * the scenario stays as a passing regression without that marker.
 */

import assert from "node:assert/strict";
import { describe, test } from "node:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";
import { toMarkdown } from "@stll/folio-core/markdown";
import {
  createFolioAITextRangeHandle,
  docxToMarkdown,
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationBatchInput,
  FolioDocxReviewer,
  type FolioDocxReviewerOptions,
} from "@stll/folio-core/server";

import { applyChecked } from "../support/batch-outcome.ts";
import {
  AUTHOR,
  commentDocument,
  directNumberedDocument,
  notesDocument,
  openReviewer,
  plainDocument,
  storiesDocument,
  styleNumberedDocument,
  tableDocument,
  TEXT_BOX_TEXT,
  toArrayBuffer,
} from "../support/documents.ts";
import { runFlow } from "../support/fuzz.ts";
import { saveAndReopen } from "../support/invariants.ts";
import {
  expectedFailure,
  FINDING_SYMPTOMS,
  KNOWN_FAILING_FLOWS,
} from "../support/known-issues.ts";
import { ENABLED_RELATIONS } from "../support/metamorphic.ts";
import {
  coreBatch,
  type Mode,
  MODES,
  type Operation,
} from "../support/operations.ts";
import { rowsOf } from "../support/oracle.ts";
import { MARKDOWN_READ_OPTIONS } from "../support/readers.ts";

type Reviewer = Awaited<ReturnType<typeof openReviewer>>;

// Compare cloneable document facts on both sides: structuredClone excludes
// source-binding symbols attached to the live document by the parser.
const documentSnapshot = (reviewer: Reviewer) =>
  structuredClone(reviewer.toDocument());
type Story = Parameters<Reviewer["snapshotStory"]>[0];

const applyTo = (
  reviewer: Reviewer,
  story: Story,
  operation: Operation,
  mode: Mode,
) => {
  const batch = coreBatch([operation], mode) as never;
  const result =
    story.type === "main"
      ? reviewer.applyDocumentOperations(batch, {
          undefinedReferences: "refuse",
        })
      : reviewer.applyDocumentOperationsToStory({
          undefinedReferences: "refuse",
          story,
          batch,
        });
  assert.equal(result.applied.length, 1, JSON.stringify(result.issues));
};

describe("findings not yet filed", () => {
  test("a footnote suggested twice around a save, with body suggestions, saves", async () => {
    const footnote = { type: "footnote", noteId: 1 } as const;
    let reviewer = await openReviewer(await notesDocument());
    const note = () =>
      rowsOf(reviewer, footnote)[0] as { id: string; text: string };
    const lastBody = () => reviewer.getContent().at(-1) as { id: string };
    const { id, text } = note();
    const range = createFolioAITextRangeHandle({
      blockId: id,
      text,
      startOffset: 0,
      endOffset: 7,
    });
    applyTo(
      reviewer,
      footnote,
      { type: "formatRange", range, formatting: { italic: true } },
      "suggested",
    );
    applyTo(
      reviewer,
      { type: "main" },
      { type: "insertAfterBlock", blockId: lastBody().id, text: "One." },
      "suggested",
    );
    // Suggestions stay out of the package: this saves the document before them.
    reviewer = await openReviewer(new Uint8Array(await reviewer.toBuffer()));
    applyTo(
      reviewer,
      footnote,
      { type: "replaceBlock", blockId: note().id, text: "Rewritten note." },
      "suggested",
    );
    applyTo(
      reviewer,
      { type: "main" },
      { type: "insertBeforeBlock", blockId: lastBody().id, text: "Two." },
      "suggested",
    );
    await reviewer.toBuffer();
  });

  // The finding is the legacy engine's; the canonical session takes the
  // comment with the words it covers.
  const replaceCommentedWords = async (
    session: NonNullable<FolioDocxReviewerOptions["session"]>,
  ) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      toArrayBuffer(await plainDocument()),
      {
        author: AUTHOR,
        session,
      },
    );
    const block = reviewer
      .getContent()
      .find((candidate) => /\p{L}{3,}/u.test(candidate.text));
    const quote = block?.text.match(/\p{L}{3,}/u)?.[0];
    assert.ok(block && quote);
    for (const operation of [
      {
        type: "commentOnBlock",
        blockId: block.id,
        quote,
        comment: { text: "Replaced words" },
      },
      {
        type: "replaceInBlock",
        blockId: block.id,
        find: quote,
        replace: "zzz",
      },
    ] as const)
      applyTo(reviewer, { type: "main" }, operation, "direct");
    const kept = reviewer
      .getComments()
      .filter(({ text }) => text === "Replaced words");
    assert.deepEqual(
      kept,
      [],
      `${session} replacement keeps a comment over the words it replaced: ${JSON.stringify(kept.map(({ anchoredText }) => anchoredText))}`,
    );
  };

  test("the canonical session takes a comment with exactly the words it covers", () =>
    replaceCommentedWords("canonical"));

  expectedFailure(
    "MARKDOWN_DROPS_TEXT_BOX",
    "docxToMarkdown reads a text box's paragraph that getContent() lists",
    FINDING_SYMPTOMS.MARKDOWN_DROPS_TEXT_BOX,
    async () => {
      const bytes = await storiesDocument();
      const reviewer = await openReviewer(bytes);
      assert.ok(
        reviewer.getContent().some((block) => block.text === TEXT_BOX_TEXT),
      );
      const markdown = await docxToMarkdown(
        toArrayBuffer(bytes),
        MARKDOWN_READ_OPTIONS,
      );
      assert.ok(
        markdown.includes(TEXT_BOX_TEXT),
        `docxToMarkdown writes no text-box paragraph:\n${markdown}`,
      );
    },
  );

  for (const {
    seed,
    steps,
    finding,
    kind = "random",
    generation,
    relation,
  } of KNOWN_FAILING_FLOWS) {
    if (relation && !ENABLED_RELATIONS.has(relation)) continue;
    expectedFailure(
      finding,
      `the ${kind} flow with seed ${seed} (${steps} steps) does what it asked and saves it`,
      FINDING_SYMPTOMS[finding],
      async () => {
        await runFlow(seed, steps, kind, generation ? { generation } : {});
      },
    );
  }
});

test("a paragraph inserted inside a comment spanning a table reads the same before and after a save", async () => {
  const reviewer = await openReviewer(await storiesDocument());
  const start = reviewer
    .getContent()
    .find((block) => block.text === "The schedule below is binding.");
  assert.ok(start);
  applyTo(
    reviewer,
    { type: "main" },
    { type: "insertAfterBlock", blockId: start.id, text: "New clause." },
    "direct",
  );
  await saveAndReopen(reviewer, "insert inside a comment range");
});

// Fixed findings stay as plain regressions.
describe("fixed findings", () => {
  // Inserted after a paragraph whose mark a pending merge deletes, the new
  // paragraph is right after it with its properties and an inserted mark.
  // Accepting runs the merged words and the new text into one paragraph, as
  // the canonical session does; the legacy engine keeps them apart.
  const acceptedAfterInsertionBesideMerge = async (
    session: NonNullable<FolioDocxReviewerOptions["session"]>,
  ) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      toArrayBuffer(await plainDocument()),
      {
        author: AUTHOR,
        session,
      },
    );
    const buyer = reviewer
      .getContent()
      .find((block) => block.text.startsWith("The Buyer"));
    assert.ok(buyer);
    for (const operation of [
      { type: "mergeBlockWithNext", blockId: buyer.id, separator: " " },
      { type: "insertAfterBlock", blockId: buyer.id, text: "New clause." },
    ] as const) {
      applyTo(reviewer, { type: "main" }, operation, "tracked-changes");
    }
    const saved = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
      {
        author: AUTHOR,
        session,
      },
    );
    saved.acceptAll();
    return (
      await FolioDocxReviewer.fromBuffer(await saved.toBuffer(), {
        author: AUTHOR,
        session,
      })
    )
      .getContent()
      .map((block) => block.text);
  };

  test("a paragraph inserted after a block with a pending tracked merge runs into it once accepted on the canonical session", async () => {
    const accepted = await acceptedAfterInsertionBesideMerge("canonical");
    const at = accepted.indexOf(
      "The Buyer pays each invoice within thirty days. New clause.",
    );
    assert.ok(at >= 0, JSON.stringify(accepted));
    assert.equal(accepted.at(at + 1), "Signed in two copies.");
  });

  test("renumbering a mark pending terminal deletion refuses without mutation (seed 1785653011)", async () => {
    const reviewer = await openReviewer(await directNumberedDocument());
    const deleted = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [
          { id: "delete", type: "deleteBlock", blockId: "5E88C024" },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    assert.equal(deleted.applied.length, 1);
    const before = documentSnapshot(reviewer);
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [
          {
            id: "numbering",
            type: "setBlockParagraphProperties",
            blockId: "31617F9A",
            properties: {
              numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
            },
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    assert.deepEqual(result.applied, []);
    assert.deepEqual(
      result.skipped.map(({ id, reason }) => ({ id, reason })),
      [{ id: "numbering", reason: "pendingParagraphMarkDeletion" }],
    );
    assert.deepEqual(documentSnapshot(reviewer), before);
    await saveAndReopen(
      reviewer,
      "refused numbering of a pending deleted paragraph mark",
    );
  });

  for (const atomic of [false, true]) {
    test(`delete/split overlap and a separate merge respect atomic=${atomic} (seed 118244301)`, async () => {
      const operations = [
        { id: "delete", type: "deleteBlock", blockId: "3CEFFC83" },
        { id: "split", type: "splitBlock", blockId: "3CEFFC83", offset: 9 },
        {
          id: "merge",
          type: "mergeBlockWithNext",
          blockId: "412DDC7F",
          separator: " ",
        },
      ] satisfies FolioDocumentOperationBatchInput["operations"];
      // What the operations answer as separate calls: the tracked deletion
      // leaves the paragraph in place with no word to split at. A batch gives
      // each operation the same answer.
      const separately = await openReviewer(await directNumberedDocument());
      const answers = operations.map((operation) => {
        const { applied, skipped } = separately.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode: "tracked-changes",
            operations: [operation],
          },
          {
            snapshot: separately.snapshot(),
            undefinedReferences: "refuse",
          },
        );
        return skipped.at(0)?.reason ?? applied.length;
      });
      assert.deepEqual(answers, [1, "staleRange", 1]);

      const reviewer = await openReviewer(await directNumberedDocument());
      const before = documentSnapshot(reviewer);
      const result = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          atomic,
          operations,
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      if (atomic) {
        assert.deepEqual(result.applied, []);
        assert.ok(
          result.skipped.some(
            ({ id, reason }) => id === "split" && reason === "staleRange",
          ),
        );
        assert.deepEqual(documentSnapshot(reviewer), before);
      } else {
        assert.deepEqual(
          result.applied.map(({ id }) => id),
          ["delete", "merge"],
        );
        assert.deepEqual(
          result.skipped.map(({ id, reason }) => ({ id, reason })),
          [{ id: "split", reason: "staleRange" }],
        );
        reviewer.acceptAll();
        const expectedTexts = [
          "Terms Unnumbered body text.",
          "Numbered clause two",
        ];
        assert.deepEqual(
          reviewer.getContent().map(({ text }) => text),
          expectedTexts,
        );
        const reopened = await openReviewer(
          new Uint8Array(await reviewer.toBuffer()),
        );
        assert.deepEqual(
          reopened.getContent().map(({ text }) => text),
          expectedTexts,
        );
      }
      await saveAndReopen(
        reviewer,
        `delete/split overlap and merge atomic=${atomic}`,
      );
    });
  }

  test("terminal deletion preserves preceding tracked paragraph formatting (seed 18568319)", async () => {
    await runFlow(18568319, 16, "random", { generation: "targeted" });
  });

  test("restyling a paragraph pending deletion refuses without changing the document (seed 1026398003)", async () => {
    for (const saved of [false, true]) {
      let reviewer = await openReviewer(await commentDocument());
      const blockId = "412DDC7F";
      const deletion = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: [{ id: "delete", type: "deleteBlock", blockId }],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      assert.equal(deletion.applied.length, 1);
      if (saved)
        reviewer = await openReviewer(
          new Uint8Array(await reviewer.toBuffer()),
        );
      const before = documentSnapshot(reviewer);
      const operation = {
        id: "restyle",
        type: "setBlockParagraphProperties",
        blockId,
        properties: { styleId: null },
      } as const satisfies FolioDocumentOperation;
      const result = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: [operation],
        },
        { undefinedReferences: "refuse" },
      );
      assert.deepEqual(result.applied, []);
      assert.deepEqual(
        result.skipped.map(({ id, reason }) => ({ id, reason })),
        [{ id: "restyle", reason: "pendingParagraphMarkDeletion" }],
      );
      assert.deepEqual(documentSnapshot(reviewer), before);
      await saveAndReopen(
        reviewer,
        "refused restyle of a pending deleted paragraph mark",
      );
    }
  });

  for (const resolution of ["accept", "reject"] as const) {
    test(`${resolution}ing tracked changes in a text box and the paragraph drawing it, after a reopen, saves a package that reopens`, async () => {
      const reviewer = await openReviewer(await storiesDocument());
      const blockOf = (prefix: string) => {
        const block = reviewer
          .getContent()
          .find((candidate) => candidate.text.startsWith(prefix));
        assert.ok(block, prefix);
        return block.id;
      };
      const edit = (prefix: string, find: string) =>
        applyTo(
          reviewer,
          { type: "main" },
          {
            type: "replaceInBlock",
            blockId: blockOf(prefix),
            find,
            replace: "amended",
          },
          "tracked-changes",
        );
      edit("The box beside", "beside");
      edit(TEXT_BOX_TEXT, "Boxed");
      const reopened = await openReviewer(
        new Uint8Array(await reviewer.toBuffer()),
      );
      if (resolution === "accept") reopened.acceptAll();
      else reopened.rejectAll();
      await openReviewer(new Uint8Array(await reopened.toBuffer()));
    });
  }
});

describe("findings of the metamorphic relations (support/metamorphic.ts) and their sweeps", () => {
  const apply = (
    reviewer: Reviewer,
    mode: (typeof MODES)[number],
    operations: Record<string, unknown>[],
  ) =>
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: operations.map((operation, index) => ({
          id: `op-${index + 1}`,
          ...operation,
        })),
      } as never,
      { undefinedReferences: "refuse" },
    );
  const blockId = (reviewer: Reviewer, text: string): string => {
    const block = reviewer
      .getContent()
      .find((candidate) => candidate.text === text);
    assert.ok(block, `no block "${text}"`);
    return block.id;
  };
  const reopen = async (reviewer: Reviewer) =>
    openReviewer(new Uint8Array(await reviewer.toBuffer()));

  const assertFieldKept = async (
    reviewer: Reviewer,
    text: string,
    field: "previewRuns" | "directIndentation",
  ): Promise<void> => {
    const pick = (from: Reviewer) => {
      const block = from
        .getContent()
        .find((candidate) => candidate.text === text);
      assert.ok(block, "Expected the paragraph under comparison");
      if (block.kind === "diagnostic")
        assert.fail("Expected paragraph fields, got a diagnostic block");
      return block[field];
    };
    assert.deepEqual(
      pick(await reopen(reviewer)),
      pick(reviewer),
      `the live ${field} of "${text}" is not what the saved package reads`,
    );
  };

  test("a restyled paragraph previews its new style before a save", async () => {
    const reviewer = await openReviewer(await plainDocument());
    const text = "The Buyer pays each invoice within thirty days.";
    apply(reviewer, "direct", [
      {
        type: "setBlockParagraphProperties",
        blockId: blockId(reviewer, text),
        properties: { styleId: "Heading2" },
      },
    ]);
    await assertFieldKept(reviewer, text, "previewRuns");
  });

  test("a paragraph inserted after a bold heading previews its own direct bold off before a save", async () => {
    const reviewer = await openReviewer(await styleNumberedDocument());
    apply(reviewer, "direct", [
      {
        type: "insertAfterBlock",
        blockId: blockId(reviewer, "Definitions"),
        text: "Inserted.",
      },
    ]);
    await assertFieldKept(reviewer, "Inserted.", "previewRuns");
  });

  test("a paragraph inserted with a numbered heading style reads its indentation before a save", async () => {
    const reviewer = await openReviewer(await styleNumberedDocument());
    apply(reviewer, "direct", [
      {
        type: "insertAfterBlock",
        blockId: blockId(reviewer, "The Buyer pays on delivery."),
        text: "Inserted.",
        styleId: "Heading2",
      },
    ]);
    await assertFieldKept(reviewer, "Inserted.", "previewRuns");
    await assertFieldKept(reviewer, "Inserted.", "directIndentation");
  });

  test("a reply reads the same in toMarkdown before and after a save", async () => {
    const reviewer = await openReviewer(await plainDocument());
    apply(reviewer, "direct", [
      {
        type: "commentOnBlock",
        blockId: blockId(
          reviewer,
          "The Buyer pays each invoice within thirty days.",
        ),
        comment: { text: "Why thirty?" },
      },
    ]);
    const [comment] = reviewer.getComments();
    assert.ok(comment);
    reviewer.replyTo(comment, { text: "Market standard." });
    assert.equal(
      toMarkdown((await reopen(reviewer)).toDocument()),
      toMarkdown(reviewer.toDocument()),
      "toMarkdown reads otherwise after the save",
    );
  });

  test("deleting the last paragraph tracked and accepting it leaves what deleting it directly does", async () => {
    const texts: Record<string, string[]> = {};
    for (const mode of ["direct", "tracked-changes"] as const) {
      const reviewer = await openReviewer(await plainDocument());
      apply(reviewer, mode, [
        {
          type: "deleteBlock",
          blockId: blockId(reviewer, "Signed in two copies."),
        },
      ]);
      const saved = await reopen(reviewer);
      saved.acceptAll();
      texts[mode] = (await reopen(saved))
        .getContent()
        .map((block) => block.text);
    }
    assert.deepEqual(
      texts["tracked-changes"],
      texts["direct"],
      "[directTracked] deleted tracked and accepted (actual) vs deleted directly (expected)",
    );
  });

  test("rejecting a tracked replacement of the last paragraph gives the document back", async () => {
    const reviewer = await openReviewer(await plainDocument());
    const before = reviewer.getContent().map((block) => block.text);
    const last = blockId(reviewer, "Signed in two copies.");
    apply(reviewer, "tracked-changes", [
      { type: "deleteBlock", blockId: last },
      { type: "insertAfterBlock", blockId: last, text: "Inserted." },
    ]);
    const saved = await reopen(reviewer);
    saved.rejectAll();
    assert.deepEqual(
      (await reopen(saved)).getContent().map((block) => block.text),
      before,
      "[rejectAll] rejected (actual) vs the document before (expected)",
    );
  });

  // Both comments cover the paragraph's first word, which the replacement
  // takes. The legacy engine lends them the new words; the canonical session
  // takes them with the words they covered. Direct and accepted agree on both.
  const anchorsAfterReplacingTwiceCommentedText = async (
    session: NonNullable<FolioDocxReviewerOptions["session"]>,
  ) => {
    const open = (buffer: ArrayBuffer) =>
      FolioDocxReviewer.fromBuffer(buffer, { author: AUTHOR, session });
    const anchors: Record<string, (string | undefined)[]> = {};
    for (const mode of ["direct", "tracked-changes"] as const) {
      const reviewer = await open(toArrayBuffer(await plainDocument()));
      const text = "This agreement is made between the parties named below.";
      const id = blockId(reviewer, text);
      const range = (startOffset: number, endOffset: number) =>
        createFolioAITextRangeHandle({
          blockId: id,
          text,
          startOffset,
          endOffset,
        });
      apply(reviewer, mode, [
        { type: "commentOnRange", range: range(0, 4), comment: { text: "a" } },
      ]);
      apply(reviewer, mode, [
        {
          type: "commentOnRange",
          range: range(0, 4),
          comment: { text: "b" },
        },
      ]);
      const replacement = apply(reviewer, mode, [
        { type: "replaceBlock", blockId: id, text: "New clause text." },
      ]);
      assert.equal(
        replacement.applied.length,
        1,
        JSON.stringify(replacement.issues),
      );
      const saved = await open(await reviewer.toBuffer());
      saved.acceptAll();
      anchors[mode] = (await open(await saved.toBuffer()))
        .getComments()
        .map((comment) => comment.anchoredText);
    }
    assert.deepEqual(
      anchors["tracked-changes"],
      anchors["direct"],
      "[directTracked] anchors tracked and accepted (actual) vs direct (expected)",
    );
    return anchors["direct"];
  };

  test("two comments covering the same text anchor alike directly and tracked-then-accepted on the canonical session", async () => {
    assert.deepEqual(
      await anchorsAfterReplacingTwiceCommentedText("canonical"),
      [],
    );
  });

  test("a batch that inserts a row and deletes the row below it deletes that row", async () => {
    const reviewer = await openReviewer(await tableDocument());
    await applyChecked(
      reviewer,
      [
        { type: "deleteTableRow", blockId: blockId(reviewer, "Gadget") },
        {
          type: "insertTableRow",
          blockId: blockId(reviewer, "Widget"),
          position: "after",
        },
      ],
      "direct",
      "row insert and delete",
    );
  });
});
