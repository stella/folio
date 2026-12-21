/**
 * Deleting the paragraph that ends a section.
 *
 * A section's properties live on the mark of its last paragraph (ECMA-376
 * Part 1 §17.6.18). Deleting that paragraph deletes the break, and the
 * content before it becomes part of the following section, whose properties
 * it takes, which is also what accepting the same deletion tracked already
 * did. The direct edit used to report success and leave a reviewer
 * whose save threw, because the save saw a section vanish that no edit had
 * accounted for.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import {
  buildSectionsDocx,
  SECTIONS_FIXTURE_PARTS,
  SECTIONS_FIXTURE_TEXT,
} from "./__fixtures__/sections";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIEditApplyMode } from "./types";

const open = async (bytes: ArrayBuffer): Promise<FolioDocxReviewer> =>
  await FolioDocxReviewer.fromBuffer(bytes, { author: "Reviewer" });

const blockId = (reviewer: FolioDocxReviewer, text: string): string => {
  const block = reviewer
    .getContent()
    .find((candidate) => candidate.text === text);
  if (!block) throw new Error(`no block "${text}"`);
  return block.id;
};

const deleteBlock = (
  reviewer: FolioDocxReviewer,
  text: string,
  mode: FolioAIEditApplyMode,
) =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [
        { id: "delete", type: "deleteBlock", blockId: blockId(reviewer, text) },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );

const documentXml = async (bytes: ArrayBuffer): Promise<string> => {
  const xml = await (
    await ZipArchive.read(bytes)
  )
    .entry("word/document.xml")
    ?.text();
  if (xml === undefined) throw new Error("no document part");
  return xml;
};

const markParagraphBreakDeleted = async (
  bytes: ArrayBuffer,
  text: string,
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(bytes);
  const part = zip.entry("word/document.xml");
  if (!part) throw new Error("no document part");
  const xml = await part.text();
  const run = `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const marked =
    `<w:p><w:pPr><w:rPr>` +
    `<w:del w:id="7" w:author="Reviewer" w:date="2026-10-19T00:00:00Z"/>` +
    `</w:rPr></w:pPr>${run}</w:p>`;
  if (!xml.includes(`<w:p>${run}</w:p>`))
    throw new Error("paragraph not found");
  zip.set("word/document.xml", xml.replace(`<w:p>${run}</w:p>`, marked));
  return (await zip.generate({ compression: "store" })).buffer;
};

const firstCellParagraph = (reviewer: FolioDocxReviewer) => {
  const table = reviewer
    .toDocument()
    .package.document.content.find((block) => block.type === "table");
  const paragraph =
    table?.type === "table"
      ? table.rows.at(0)?.cells.at(0)?.content.at(0)
      : undefined;
  if (paragraph?.type !== "paragraph")
    throw new Error("no first cell paragraph");
  return paragraph;
};

/** Each top-level paragraph's text and whether it ends a section, in order. */
const sectionsOf = (
  reviewer: FolioDocxReviewer,
): { text: string; endsSection: boolean }[] =>
  reviewer.getContent().flatMap((block) => {
    if (block.table) return [];
    const paragraph = reviewer
      .toDocument()
      .package.document.content.find(
        (candidate) =>
          candidate.type === "paragraph" && candidate.paraId === block.id,
      );
    return [
      {
        text: block.text,
        endsSection:
          paragraph?.type === "paragraph" &&
          paragraph.sectionProperties !== undefined,
      },
    ];
  });

describe("deleting the paragraph that ends a section", () => {
  test("direct block deletion before a table removes the selected paragraph", async () => {
    const source = await buildSectionsDocx();
    const direct = await open(source);
    expect(
      deleteBlock(direct, SECTIONS_FIXTURE_TEXT.twoOpens, "direct").applied,
    ).toHaveLength(1);
    expect(
      sectionsOf(direct).some(
        ({ text }) => text === SECTIONS_FIXTURE_TEXT.twoOpens,
      ),
    ).toBe(false);
  });

  test("accepting only the paragraph-mark deletion runs its text into the table", async () => {
    const reviewer = await open(
      await markParagraphBreakDeleted(
        await buildSectionsDocx(),
        SECTIONS_FIXTURE_TEXT.twoOpens,
      ),
    );
    const cellId = firstCellParagraph(reviewer).paraId;

    reviewer.acceptAll();

    const survivor = firstCellParagraph(reviewer);
    expect(survivor.paraId).toBe(cellId);
    expect(survivor.pPrMark).toBeUndefined();
    expect(reviewer.getContent().find((block) => block.table)?.text).toBe(
      SECTIONS_FIXTURE_TEXT.twoOpens + SECTIONS_FIXTURE_TEXT.cell,
    );
  });

  test.each(["canonical"] as const)(
    "%s merges its section into the next one and saves in direct mode",
    async (session) => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await buildSectionsDocx(),
        { author: "Reviewer", session },
      );

      const result = deleteBlock(
        reviewer,
        SECTIONS_FIXTURE_TEXT.oneCloses,
        "direct",
      );
      expect(result.applied).toHaveLength(1);
      expect(result.issues).toEqual([]);

      const saved = await reviewer.save();
      expect(saved.type).toBe("full-repack");
      if (saved.type === "repackRefused") throw new Error("refused");
      const xml = await documentXml(saved.buffer);
      // Two section records left: the landscape one, and the body's own.
      expect(xml.match(/<w:sectPr\b/gu)).toHaveLength(2);
      // The merged section's own header references went with its record.
      expect(xml).not.toContain("rIdHeaderOneDefault");

      const reopened = await FolioDocxReviewer.fromBuffer(saved.buffer, {
        author: "Reviewer",
        session,
      });
      const notes = reviewer.getNotesAsText();
      expect(notes).toBe(reopened.getNotesAsText());
      // Canonical retires a header or footer whose last section reference
      // goes: the next section states its own default header.
      const savedZip = await ZipArchive.read(saved.buffer);
      const { file, text } = SECTIONS_FIXTURE_PARTS.rIdHeaderOneDefault;
      expect(savedZip.has(`word/${file}`)).toBe(false);
      expect(notes.includes(text)).toBe(false);
      // The next section showed the merged one's default footer and first
      // header, so it states them now; the final section states the header.
      const footer = SECTIONS_FIXTURE_PARTS.rIdFooterOneDefault;
      expect(savedZip.has(`word/${footer.file}`)).toBe(true);
      expect(notes).toContain(footer.text);
      expect(notes).toContain("Header one first.");
      expect(sectionsOf(reopened)).toEqual([
        { text: SECTIONS_FIXTURE_TEXT.oneOpens, endsSection: false },
        { text: SECTIONS_FIXTURE_TEXT.twoOpens, endsSection: false },
        { text: SECTIONS_FIXTURE_TEXT.twoCloses, endsSection: true },
        { text: SECTIONS_FIXTURE_TEXT.threeOpens, endsSection: false },
        { text: SECTIONS_FIXTURE_TEXT.threeCloses, endsSection: false },
      ]);
    },
  );

  test("reaches the same document as accepting the tracked and suggested deletion", async () => {
    const source = await buildSectionsDocx();
    const direct = await open(source);
    deleteBlock(direct, SECTIONS_FIXTURE_TEXT.oneCloses, "direct");
    const expected = sectionsOf(await open(await direct.toBuffer()));

    for (const mode of ["tracked-changes", "suggested"] as const) {
      const reviewer = await open(source);
      expect(
        deleteBlock(reviewer, SECTIONS_FIXTURE_TEXT.oneCloses, mode).applied,
      ).toHaveLength(1);
      // Pending, the section is still there, and the package still saves.
      expect(sectionsOf(await open(await reviewer.toBuffer()))).toContainEqual({
        text: mode === "suggested" ? SECTIONS_FIXTURE_TEXT.oneCloses : "",
        endsSection: true,
      });
      if (mode === "suggested")
        expect(reviewer.acceptSuggestion("delete")).toBe(true);
      reviewer.acceptAll();
      const reopened = await open(await reviewer.toBuffer());
      expect(sectionsOf(reopened)).toEqual(expected);
      expect(reviewer.getNotesAsText()).toBe(reopened.getNotesAsText());
    }
  });

  test("keeps saving after a later edit moves the remaining section breaks", async () => {
    const reviewer = await open(await buildSectionsDocx());
    deleteBlock(reviewer, SECTIONS_FIXTURE_TEXT.oneCloses, "direct");

    const later = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          {
            id: "insert",
            type: "insertBeforeBlock",
            blockId: blockId(reviewer, SECTIONS_FIXTURE_TEXT.oneOpens),
            text: "Lead.",
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(later.applied).toHaveLength(1);

    const reopened = await open(await reviewer.toBuffer());
    expect(sectionsOf(reopened).map(({ text }) => text)).toContain("Lead.");
  });

  test("restores the section when the deletion is undone", async () => {
    const reviewer = await open(await buildSectionsDocx());
    const result = deleteBlock(
      reviewer,
      SECTIONS_FIXTURE_TEXT.oneCloses,
      "direct",
    );
    expect(result.undoHandle).not.toBeNull();
    if (!result.undoHandle) return;

    expect(reviewer.undoDocumentOperations(result.undoHandle).status).toBe(
      "undone",
    );
    expect(reviewer.getNotesAsText()).toContain("Header one default.");
    expect(reviewer.getNotesAsText()).toContain("Footer one default.");

    const xml = await documentXml(await reviewer.toBuffer());
    expect(xml.match(/<w:sectPr\b/gu)).toHaveLength(3);
  });
});

describe("merging across the paragraph that ends a section", () => {
  const merge = async (text: string) => {
    const reviewer = await open(await buildSectionsDocx());
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          {
            id: "merge",
            type: "mergeBlockWithNext",
            blockId: blockId(reviewer, text),
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.applied).toHaveLength(1);
    return sectionsOf(await open(await reviewer.toBuffer()));
  };

  test("into it: the joined paragraph still ends the section", async () => {
    expect((await merge(SECTIONS_FIXTURE_TEXT.oneOpens)).slice(0, 2)).toEqual([
      {
        text: SECTIONS_FIXTURE_TEXT.oneOpens + SECTIONS_FIXTURE_TEXT.oneCloses,
        endsSection: true,
      },
      { text: SECTIONS_FIXTURE_TEXT.twoOpens, endsSection: false },
    ]);
  });

  test("out of it: the break goes, and the section runs on into the next", async () => {
    expect((await merge(SECTIONS_FIXTURE_TEXT.oneCloses)).slice(0, 2)).toEqual([
      { text: SECTIONS_FIXTURE_TEXT.oneOpens, endsSection: false },
      {
        text: SECTIONS_FIXTURE_TEXT.oneCloses + SECTIONS_FIXTURE_TEXT.twoOpens,
        endsSection: false,
      },
    ]);
  });
});
