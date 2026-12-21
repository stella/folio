import { expect, test } from "bun:test";

import { resolveStateStory } from "../__tests__/reference-editor/markupViewProjection";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperationBatchInput,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

const open = async (markdown: string) => {
  const bytes = (await ensureParaIds(await createDocx(fromMarkdown(markdown))))
    .docx;
  return FolioDocxReviewer.fromBuffer(bytes, { author: "Test" });
};

const reopen = async (reviewer: FolioDocxReviewer) =>
  FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), { author: "Test" });

const blockId = (reviewer: FolioDocxReviewer, text: string) => {
  const block = reviewer
    .getContent()
    .find((candidate) => candidate.text === text);
  if (!block) throw new Error(`Missing paragraph: ${text}`);
  return block.id;
};

const previewOf = (reviewer: FolioDocxReviewer, text: string) =>
  reviewer.getContent().find((block) => block.text === text)?.previewRuns;

test.each(["direct", "tracked-changes"] as const)(
  "inserted table cells resolve default run styles before save (%s)",
  async (mode) => {
    const reviewer = await open("# Heading\n\nBody clause.");
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [
          {
            id: "table",
            type: "insertTable",
            blockId: blockId(reviewer, "Body clause."),
            rows: [
              ["Term", "Value"],
              ["Period", "12 months"],
            ],
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    const saved = await reopen(reviewer);
    for (const cellText of ["Term", "Value", "Period", "12 months"]) {
      expect(previewOf(reviewer, cellText)).toEqual(previewOf(saved, cellText));
      expect(previewOf(reviewer, cellText)).toEqual([
        { text: cellText, fontSizePt: 11, fontFamily: "Arial" },
      ]);
    }
  },
);

test("a tracked merge separator uses its owning paragraph's run style", async () => {
  const reviewer = await open(
    "# Removed heading\n\nFirst body.\n\nSecond body.\n\n**Bold tail**\n\n# Following heading",
  );
  const heading = blockId(reviewer, "Removed heading");
  const first = blockId(reviewer, "First body.");
  const second = blockId(reviewer, "Second body.");
  const bold = blockId(reviewer, "Bold tail");
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        { id: "delete-heading", type: "deleteBlock", blockId: heading },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  reviewer.acceptAll();
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        {
          id: "merge-first",
          type: "mergeBlockWithNext",
          blockId: first,
          separator: " ",
        },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  reviewer.acceptAll();
  // The accepted merge removed the first paragraph's mark: the paragraph
  // left is the second, whose mark ends the joined text.
  expect(reviewer.getContent().some((block) => block.id === first)).toBe(false);
  const secondMerge = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        {
          id: "merge-second",
          type: "mergeBlockWithNext",
          blockId: second,
          separator: " ",
        },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(secondMerge.applied).toHaveLength(1);
  const merged = reviewer.getContent().find((block) => block.id === second);
  expect(merged?.previewRuns).toBeDefined();
  expect(merged?.previewRuns).toEqual(
    (await reopen(reviewer)).getContent().find((block) => block.id === second)
      ?.previewRuns,
  );
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        {
          id: "merge-bold",
          type: "mergeBlockWithNext",
          blockId: bold,
          separator: " ",
        },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  const boldPreview = reviewer
    .getContent()
    .find((block) => block.id === bold)?.previewRuns;
  expect(boldPreview?.at(-1)).toEqual(
    expect.objectContaining({ bold: true, fontSizePt: 11 }),
  );
  expect(boldPreview?.at(-1)?.text.endsWith(" ")).toBe(true);
  expect(boldPreview).toEqual(
    (await reopen(reviewer)).getContent().find((block) => block.id === bold)
      ?.previewRuns,
  );
});

test("a direct merge after a tracked replacement reads the same run formatting after save", async () => {
  const reviewer = await open(
    "# Price Schedule\n\nThe prices below apply.\n\nTaxes are extra.",
  );
  const heading = blockId(reviewer, "Price Schedule");
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        {
          id: "replace-heading",
          type: "replaceBlock",
          blockId: heading,
          text: "Delivery notice.",
        },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  const merged = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "direct",
      operations: [
        {
          id: "merge",
          type: "mergeBlockWithNext",
          blockId: heading,
          separator: " ",
        },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(merged.applied).toHaveLength(1);
  expect(reviewer.getContent()).toEqual((await reopen(reviewer)).getContent());
});

test("a later tracked merge does not borrow formatting from a resolved heading", async () => {
  const reviewer = await open(
    "# Service Agreement\n\nThis agreement is made between the parties named below.\n\nThe Supplier delivers the goods on time and in good order.\n\nThe Buyer pays each invoice within thirty days.\n\nSigned in two copies.",
  );
  const [heading, clause, supplier, , closing] = reviewer
    .getContent()
    .map((block) => block.id);
  if (!heading || !clause || !supplier || !closing)
    throw new Error("Missing fixture paragraphs");
  const apply = (
    mode: "suggested" | "tracked-changes",
    operations: FolioDocumentOperationBatchInput["operations"],
  ) =>
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
  apply("suggested", [
    { id: "suggest-delete", type: "deleteBlock", blockId: heading },
    {
      id: "suggest-replace",
      type: "replaceInBlock",
      blockId: clause,
      find: "This",
      replace: "revised",
    },
  ]);
  apply("tracked-changes", [
    { id: "delete-closing", type: "deleteBlock", blockId: closing },
    {
      id: "merge-first",
      type: "mergeBlockWithNext",
      blockId: supplier,
      separator: " ",
    },
  ]);
  const removedBreak = reviewer
    .getChanges()
    .find((change) => change.type === "paragraphMarkDeleted");
  if (!removedBreak) throw new Error("Missing pending paragraph break");
  expect(reviewer.rejectChange(removedBreak)).toBe(true);
  reviewer.acceptAll();
  // The accepted deletion of the closing paragraph removed the break before
  // it, so the paragraph holding the supplier clause is the one whose mark
  // stayed: the closing paragraph's.
  const merged = reviewer
    .getContent()
    .find((block) => block.text.startsWith("The Supplier delivers"))?.id;
  if (!merged || merged === supplier)
    throw new Error("Missing the merged paragraph");
  apply("tracked-changes", [
    {
      id: "replace-clause",
      type: "replaceInBlock",
      blockId: clause,
      find: "below",
      replace: "the Customer",
    },
    {
      id: "merge-again",
      type: "mergeBlockWithNext",
      blockId: merged,
      separator: " ",
    },
  ]);
  const live = reviewer
    .getContent()
    .find((block) => block.id === merged)?.previewRuns;
  const saved = (await reopen(reviewer))
    .getContent()
    .find((block) => block.id === merged)?.previewRuns;
  expect(live).toEqual(saved);
  expect(live?.at(-1)?.fontSizePt).toBe(11);
});

test.each([1, 2, 3, 4, 5, 6])(
  "accepting a merge between heading and body keeps run formatting across save (level %s)",
  async (level) => {
    for (const headingPosition of ["first", "last"] as const) {
      for (const resolution of ["all", "individual"] as const) {
        const heading = `${"#".repeat(level)} Heading`;
        const body = "Plain **bold** and *italic* body.";
        const markdown =
          headingPosition === "first"
            ? `${heading}\n\n${body}`
            : `${body}\n\n${heading}`;
        const source = await open(markdown);
        const direct = await reopen(source);
        const tracked = await reopen(source);
        const first = source.getContent().at(0);
        const second = source.getContent().at(1);
        if (!first || !second) throw new Error("Missing merged paragraphs");
        for (const [mode, reviewer] of [
          ["direct", direct],
          ["tracked-changes", tracked],
        ] as const) {
          expect(
            reviewer.applyDocumentOperations(
              {
                version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                mode,
                operations: [
                  {
                    id: "merge",
                    type: "mergeBlockWithNext",
                    blockId: first.id,
                    separator: " ",
                  },
                ],
              },
              { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
            ).applied,
          ).toHaveLength(1);
        }
        if (resolution === "all") {
          const resolved = resolveStateStory(tracked.state, "accept");
          let replayed = tracked.state.doc;
          for (const step of resolved.steps) {
            const result = step.apply(replayed);
            expect(result.failed).toBeNull();
            if (!result.doc)
              throw new Error("A paragraph merge resolution step failed");
            replayed = result.doc;
          }
          expect(replayed.eq(resolved.resolved)).toBe(true);
          expect(tracked.acceptAll().resolved).toBeGreaterThan(0);
        } else {
          expect(tracked.getChanges().length).toBeGreaterThan(0);
          // The removed mark and the properties it carries onto the paragraph
          // left are one change: accepting it resolves both entries.
          for (
            let change = tracked.getChanges()[0];
            change;
            change = tracked.getChanges()[0]
          ) {
            expect(tracked.acceptChange(change)).toBe(true);
          }
        }
        expect(tracked.getContent()).toEqual(
          (await reopen(tracked)).getContent(),
        );
        // The direct merge and the accepted one both leave the second
        // paragraph, whose mark stays, and read the same.
        const [resolvedBlock] = tracked.getContent();
        expect(resolvedBlock?.id).toBe(second.id);
        expect(tracked.getContent()).toEqual(direct.getContent());
      }
    }
  },
);
