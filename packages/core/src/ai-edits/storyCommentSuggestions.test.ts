/**
 * A suggested comment in a note story is a pending suggestion of that story.
 *
 * A proposed comment has no revision record, so the story it belongs to is
 * the one its anchor is in. A comment proposed on a footnote or endnote
 * paragraph was claimed by no story: it was missing from the exported
 * suggestions, could not be accepted, and a save (which writes pending
 * suggestions as rejected) dropped it.
 */
import { expect, test } from "bun:test";

import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const paragraph = (text: string): Paragraph => ({
  type: "paragraph",
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const notesPackage = async () => {
  const document = fromMarkdown("Body words.");
  document.package.footnotes = [
    { type: "footnote", id: 1, content: [paragraph("Footnote words.")] },
  ];
  document.package.endnotes = [
    { type: "endnote", id: 1, content: [paragraph("Endnote words.")] },
  ];
  document.package.document.content.push({
    type: "paragraph",
    content: [
      { type: "run", content: [{ type: "text", text: "Noted." }] },
      { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
      { type: "run", content: [{ type: "endnoteRef", id: 1 }] },
    ],
  });
  return (await prepareCanonicalDocxInput(await createDocx(document))).unwrap();
};

for (const type of ["footnote", "endnote"] as const)
  test(`a comment suggested in a ${type} is pending there, accepts and saves`, async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      (await notesPackage()).slice().buffer,
      { author: "Reviewer" },
    );
    const story = { type, noteId: 1 } as const;
    const note = reviewer.getNoteStory(story);
    const first = note?.content.find((block) => block.type === "paragraph");
    const blockId = first?.type === "paragraph" ? first.paraId : undefined;
    expect(blockId).toBeDefined();
    const applied = reviewer.applyDocumentOperationsToStory({
      story,
      batch: {
        version: 1,
        mode: "suggested",
        operations: [
          {
            id: "proposal",
            type: "commentOnBlock",
            blockId: blockId ?? "",
            comment: { text: "Check this." },
          },
        ],
      },
    });
    expect(applied.status).toBe("committed");
    const pending = reviewer.exportPendingSuggestions();
    expect(
      pending.map(({ suggestionId, story: at }) => ({ suggestionId, at })),
    ).toEqual([{ suggestionId: "proposal", at: story }]);
    expect(reviewer.acceptSuggestion("proposal")).toBe(true);
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
      { author: "Reviewer" },
    );
    expect(reopened.getComments().map(({ text }) => text)).toEqual([
      "Check this.",
    ]);
  });
