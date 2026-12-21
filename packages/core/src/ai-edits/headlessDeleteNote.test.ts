/**
 * `deleteNote` deletes a footnote or endnote through the marker its reference
 * reads as. Tracked, the reference and the note's text are deleted by the
 * operation's author, so accepting removes the note and rejecting keeps both;
 * directly, the reference and the note go.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import type { FolioDocumentOperation } from "../document-operations";
import { fromMarkdown } from "../markdown";
import { createDocx, ensureParaIds } from "../server";
import type { Endnote, Footnote, Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIEditApplyMode } from "./types";

const AUTHOR = "Reviewer";

const noteBody = (text: string): Paragraph => ({
  type: "paragraph",
  content: [{ type: "run", formatting: {}, content: [{ type: "text", text }] }],
});

/** "Seller A[^1] and Buyer B[^2] see[^e1]." over footnotes 30, 10 and endnote 7. */
const buildDocx = async (): Promise<ArrayBuffer> => {
  const model = fromMarkdown("Placeholder.\n\nSecond clause.");
  const first = model.package.document.content[0];
  if (first?.type !== "paragraph") throw new Error("no fixture paragraph");
  first.content = [
    {
      type: "run",
      formatting: {},
      content: [
        { type: "text", text: "Seller A" },
        { type: "footnoteRef", id: 30 },
        { type: "text", text: " and Buyer B" },
        { type: "footnoteRef", id: 10 },
        { type: "text", text: " see" },
        { type: "endnoteRef", id: 7 },
        { type: "text", text: "." },
      ],
    },
  ];
  model.package.footnotes = [30, 10].map((id, index): Footnote => ({
    type: "footnote",
    id,
    noteType: "normal",
    content: [noteBody(`Footnote ${String(index + 1)}.`)],
  }));
  const endnote: Endnote = {
    type: "endnote",
    id: 7,
    noteType: "normal",
    content: [noteBody("Endnote one.")],
  };
  model.package.endnotes = [endnote];
  const bytes = (await ensureParaIds(new Uint8Array(await createDocx(model))))
    .docx;
  return bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  ) as ArrayBuffer;
};

const open = (buffer: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(buffer.slice(0), {
    author: AUTHOR,
    session: "canonical",
  });

type NoteKind = "footnote" | "endnote";

const partOf: Record<NoteKind, string> = {
  footnote: "word/footnotes.xml",
  endnote: "word/endnotes.xml",
};

/** What a saved package holds: body references, and each note's live and deleted text. */
const savedPackage = async (buffer: ArrayBuffer) => {
  const zip = await ZipArchive.read(buffer);
  const body = (await zip.entry("word/document.xml")?.text()) ?? "";
  const notes = async (kind: NoteKind) => {
    const xml = (await zip.entry(partOf[kind])?.text()) ?? "";
    return Object.fromEntries(
      [
        ...xml.matchAll(
          new RegExp(
            `<w:${kind}\\b(?![^>]*w:type=)[^>]*\\bw:id="(\\d+)"[^>]*>([\\s\\S]*?)</w:${kind}>`,
            "gu",
          ),
        ),
      ].map(([, id, content = ""]) => [
        id,
        {
          text: [...content.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)]
            .map(([, text]) => text)
            .join(""),
          deleted: [...content.matchAll(/<w:delText(?: [^>]*)?>([^<]*)</gu)]
            .map(([, text]) => text)
            .join(""),
          deletionAuthors: [
            ...new Set(
              [...content.matchAll(/<w:del\b[^>]*\bw:author="([^"]*)"/gu)].map(
                ([, author]) => author,
              ),
            ),
          ],
        },
      ]),
    );
  };
  // Each reference, and the author of the deletion holding it, if any.
  const references = [
    ...body.matchAll(
      /(<w:del\b[^>]*\bw:author="([^"]*)"[^>]*>(?:(?!<\/w:del>)[\s\S])*?)?<w:(footnote|endnote)Reference\b[^>]*\bw:id="(\d+)"/gu,
    ),
  ].map(([, , deletedBy, kind, id]) =>
    deletedBy === undefined
      ? `${kind}:${id}`
      : `${kind}:${id} deleted by ${deletedBy}`,
  );
  return {
    references,
    footnotes: await notes("footnote"),
    endnotes: await notes("endnote"),
  };
};

const firstBlock = (reviewer: FolioDocxReviewer) => {
  const block = reviewer.snapshot().blocks[0];
  if (block === undefined) throw new Error("no first block");
  return block;
};

const deleteNote = (
  reviewer: FolioDocxReviewer,
  mode: FolioAIEditApplyMode,
  ...markers: string[]
) => {
  const block = firstBlock(reviewer);
  const blockContentHash = reviewer.snapshot().anchors[block.id]?.contentHash;
  if (blockContentHash === undefined) throw new Error("no anchor");
  const operations = markers.map((marker, index): FolioDocumentOperation => ({
    id: `delete-${String(index)}`,
    type: "deleteNote",
    blockId: block.id,
    marker,
    precondition: { blockContentHash },
  }));
  const result = reviewer.applyDocumentOperations(
    { version: 1, mode, operations },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  return {
    applied: result.applied.map(({ id }) => id),
    skipped: result.skipped.map(({ id, reason }) => `${id}: ${reason}`),
  };
};

const LIVE_NOTES = {
  footnotes: {
    "30": { text: "Footnote 1.", deleted: "", deletionAuthors: [] },
    "10": { text: "Footnote 2.", deleted: "", deletionAuthors: [] },
  },
  endnotes: {
    "7": { text: "Endnote one.", deleted: "", deletionAuthors: [] },
  },
};
const SOURCE = {
  references: ["footnote:30", "footnote:10", "endnote:7"],
  ...LIVE_NOTES,
};

describe("deleteNote", () => {
  test("tracked: the reference and the note's text are deleted by the author", async () => {
    const source = await buildDocx();
    const reviewer = await open(source);
    expect(firstBlock(reviewer).text).toBe(
      "Seller A[^1] and Buyer B[^2] see[^e1].",
    );
    expect(deleteNote(reviewer, "tracked-changes", "[^1]")).toEqual({
      applied: ["delete-0"],
      skipped: [],
    });
    // A reference pending deletion reads as no marker: the next one renumbers.
    expect(firstBlock(reviewer).text).toBe(
      "Seller A and Buyer B[^1] see[^e1].",
    );
    const pending = await reviewer.toBuffer();
    expect(await savedPackage(pending)).toEqual({
      references: [
        `footnote:30 deleted by ${AUTHOR}`,
        "footnote:10",
        "endnote:7",
      ],
      footnotes: {
        "30": {
          text: "",
          deleted: "Footnote 1.",
          deletionAuthors: [AUTHOR],
        },
        "10": LIVE_NOTES.footnotes["10"],
      },
      endnotes: LIVE_NOTES.endnotes,
    });

    const accepted = await open(pending);
    accepted.acceptAll();
    expect(await savedPackage(await accepted.toBuffer())).toEqual({
      references: ["footnote:10", "endnote:7"],
      footnotes: { "10": LIVE_NOTES.footnotes["10"] },
      endnotes: LIVE_NOTES.endnotes,
    });

    const rejected = await open(pending);
    rejected.rejectAll();
    expect(await savedPackage(await rejected.toBuffer())).toEqual(SOURCE);
  }, 60_000);

  test("tracked: an endnote goes the same way", async () => {
    const reviewer = await open(await buildDocx());
    expect(deleteNote(reviewer, "tracked-changes", "[^e1]").skipped).toEqual(
      [],
    );
    const pending = await reviewer.toBuffer();
    expect(await savedPackage(pending)).toEqual({
      references: [
        "footnote:30",
        "footnote:10",
        `endnote:7 deleted by ${AUTHOR}`,
      ],
      footnotes: LIVE_NOTES.footnotes,
      endnotes: {
        "7": { text: "", deleted: "Endnote one.", deletionAuthors: [AUTHOR] },
      },
    });
    const accepted = await open(pending);
    accepted.acceptAll();
    expect(await savedPackage(await accepted.toBuffer())).toEqual({
      references: ["footnote:30", "footnote:10"],
      footnotes: LIVE_NOTES.footnotes,
      endnotes: {},
    });
  }, 60_000);

  test("one batch deletes several notes of the block, each by the marker it read", async () => {
    const reviewer = await open(await buildDocx());
    expect(
      deleteNote(reviewer, "tracked-changes", "[^2]", "[^1]").skipped,
    ).toEqual([]);
    reviewer.acceptAll();
    expect(await savedPackage(await reviewer.toBuffer())).toEqual({
      references: ["endnote:7"],
      footnotes: {},
      endnotes: LIVE_NOTES.endnotes,
    });
  }, 60_000);

  test("direct: the reference and the note go", async () => {
    const reviewer = await open(await buildDocx());
    expect(deleteNote(reviewer, "direct", "[^2]").skipped).toEqual([]);
    expect(firstBlock(reviewer).text).toBe(
      "Seller A[^1] and Buyer B see[^e1].",
    );
    expect(await savedPackage(await reviewer.toBuffer())).toEqual({
      references: ["footnote:30", "endnote:7"],
      footnotes: { "30": LIVE_NOTES.footnotes["30"] },
      endnotes: LIVE_NOTES.endnotes,
    });
  }, 60_000);

  test("a suggestion cannot delete a note: it stays its author's until accepted", async () => {
    const reviewer = await open(await buildDocx());
    expect(deleteNote(reviewer, "suggested", "[^1]")).toEqual({
      applied: [],
      skipped: ["delete-0: unsupportedMode"],
    });
  }, 60_000);

  test("refuses a marker the block does not show, and a reference already deleted", async () => {
    const source = await buildDocx();
    const reviewer = await open(source);
    expect(deleteNote(reviewer, "tracked-changes", "[^3]", "[^e2]")).toEqual({
      applied: [],
      skipped: ["delete-0: missingFind", "delete-1: missingFind"],
    });
    expect(deleteNote(reviewer, "tracked-changes", "[^2]").skipped).toEqual([]);
    // The deleted reference reads as no marker: only one footnote is left.
    expect(deleteNote(reviewer, "tracked-changes", "[^2]")).toEqual({
      applied: [],
      skipped: ["delete-0: missingFind"],
    });
    const saved = await savedPackage(await reviewer.toBuffer());
    expect(saved.references).toEqual([
      "footnote:30",
      `footnote:10 deleted by ${AUTHOR}`,
      "endnote:7",
    ]);
  }, 60_000);
});
