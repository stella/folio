/**
 * Deleting a paragraph that ends a section on the canonical session, through
 * a save: the deleted mark keeps its section break, so rejecting restores
 * every section and accepting joins the two around the break under the
 * properties of the one after it.
 */
import { expect, test } from "bun:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import { paragraph } from "../docx/server/build";
import { createEmptyDocument } from "../utils/createDocument";

const open = async (bytes: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(bytes, {
    author: "Editor",
    session: "canonical",
  });

const source = () => {
  const document = createEmptyDocument();
  document.package.document.content = [
    {
      ...paragraph("First section."),
      sectionProperties: { pageWidth: 10_000 },
    },
    {
      ...paragraph("Second section."),
      sectionProperties: { pageWidth: 12_000 },
    },
    paragraph("Final section."),
  ];
  return createDocx(document);
};

const pageWidths = (reviewer: FolioDocxReviewer) =>
  reviewer
    .toDocument()
    .package.document.content.flatMap((block) =>
      block.type === "paragraph" && block.sectionProperties !== undefined
        ? [block.sectionProperties.pageWidth]
        : [],
    );

const deletedBoundary = async () => {
  const reviewer = await open(await source());
  const boundary = reviewer
    .getContent()
    .find(({ text }) => text === "First section.");
  if (boundary === undefined) throw new Error("The boundary reads.");
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "delete", type: "deleteBlock", blockId: boundary.id }],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
  return open(await reviewer.toBuffer());
};

test("a saved tracked deletion of a section's last paragraph keeps its break pending", async () => {
  const reopened = await deletedBoundary();
  expect(pageWidths(reopened)).toEqual([10_000, 12_000]);
  reopened.rejectAll();
  const rejected = await open(await reopened.toBuffer());
  expect(pageWidths(rejected)).toEqual([10_000, 12_000]);
  expect(rejected.getContent().map(({ text }) => text)).toEqual([
    "First section.",
    "Second section.",
    "Final section.",
  ]);
});

test("accepting it joins the section into the one after its break", async () => {
  const reopened = await deletedBoundary();
  reopened.acceptAll();
  const accepted = await open(await reopened.toBuffer());
  expect(pageWidths(accepted)).toEqual([12_000]);
  expect(accepted.getContent().map(({ text }) => text)).toEqual([
    "Second section.",
    "Final section.",
  ]);
});

test.each(["tracked-changes", "suggested"] as const)(
  "a %s deletion before a block bookmark keeps the preceding numbered paragraph",
  async (mode) => {
    const document = createEmptyDocument();
    const previousId = "00000001";
    const boundaryId = "00000002";
    const lastId = "00000003";
    const olderRevision = 1;
    const noteId = 2;
    const numbering = paragraphNumberingReference({ numId: 2, ilvl: 0 });
    document.package.numbering = {
      abstractNums: [
        {
          abstractNumId: 1,
          levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
        },
      ],
      nums: [{ numId: 2, abstractNumId: 1 }],
    };
    document.package.footnotes = [
      { type: "footnote", id: noteId, content: [paragraph("")] },
    ];
    document.package.document.content = [
      {
        ...paragraph("Numbered clause."),
        paraId: previousId,
        formatting: { numPr: numbering },
      },
      {
        type: "paragraph",
        paraId: boundaryId,
        content: [
          { type: "run", content: [{ type: "footnoteRef", id: noteId }] },
        ],
        pPrMark: {
          kind: "del",
          info: { id: olderRevision, author: "Earlier reviewer" },
        },
        sectionProperties: { pageWidth: 10_000 },
      },
      { type: "bookmarkStart", id: 12, name: "Appendix" },
      { ...paragraph(""), paraId: lastId },
      { type: "bookmarkEnd", id: 12 },
    ];
    const bytes = await createDocx(document);
    const review = await open(bytes.slice(0));
    const direct = await open(bytes.slice(0));
    const body = (reviewer: FolioDocxReviewer) =>
      reviewer.toDocument().package.document.content;
    const original = body(review);
    const remove = (
      reviewer: FolioDocxReviewer,
      editMode: typeof mode | "direct",
    ) =>
      reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: editMode,
          operations: [
            { id: "delete", type: "deleteBlock", blockId: boundaryId },
          ],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );

    const outcome = remove(review, mode);
    expect(outcome.skipped).toEqual([]);
    const applied = outcome.applied.at(0);
    if (applied?.revisionId === undefined)
      throw new Error("Expected a deletion revision");
    const rejected = review.fork();
    if (mode === "suggested") {
      expect(rejected.rejectSuggestion("delete")).toBe(true);
      expect(review.acceptSuggestion("delete")).toBe(true);
    } else {
      expect(rejected.rejectChange(applied.revisionId)).toBe(true);
    }
    expect(body(rejected)).toEqual(original);
    expect(remove(direct, "direct").applied).toHaveLength(1);
    expect(review.acceptAll().skipped).toEqual([]);
    expect(direct.acceptAll().skipped).toEqual([]);
    expect(body(review)).toEqual(body(direct));
    expect(
      body(review)
        .filter((block) => block.type === "paragraph")
        .map(({ paraId, formatting }) => [paraId, formatting?.numPr]),
    ).toEqual([
      [previousId, numbering],
      [lastId, undefined],
    ]);
  },
);
