import { describe, expect, test } from "bun:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { Document, Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import { hashFolioAIBlockText } from "./snapshot";

const open = (buf: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(buf.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });

const apply = (
  rev: FolioDocxReviewer,
  operations: Parameters<
    FolioDocxReviewer["applyDocumentOperations"]
  >[0]["operations"],
  mode: "direct" | "tracked-changes",
) =>
  rev.applyDocumentOperations(
    { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, operations, mode },
    { snapshot: rev.snapshot(), undefinedReferences: "refuse" },
  );

const blockSummary = (rev: FolioDocxReviewer) =>
  rev.snapshot().blocks.map(({ id, kind, displayLabel, text }) => ({
    id,
    kind,
    displayLabel,
    text,
  }));

describe("tracked deletion of the final paragraph after an emptied predecessor", () => {
  const verifyCase = async (
    prevPara: Paragraph,
    expectedKind: "paragraph" | "listItem",
    comments?: Document["package"]["document"]["comments"],
  ) => {
    const doc: Document = {
      package: {
        readerCaptures: {},
        document: {
          content: [
            prevPara,
            {
              type: "paragraph",
              paraId: "00000002",
              content: [
                { type: "run", content: [{ type: "text", text: "Closing." }] },
              ],
            },
          ],
          finalSectionProperties: { pageWidth: 12240, pageHeight: 15840 },
          ...(comments === undefined ? {} : { comments }),
        },
        numbering: {
          abstractNums: [
            {
              abstractNumId: 1,
              levels: [
                { ilvl: 0, numFmt: "decimal", lvlText: "%1.", start: 1 },
              ],
            },
            {
              abstractNumId: 2,
              levels: [{ ilvl: 0, numFmt: "bullet", lvlText: "•", start: 1 }],
            },
          ],
          nums: [
            { numId: 1, abstractNumId: 1 },
            { numId: 2, abstractNumId: 2 },
          ],
        },
        styles: {
          styles: [
            {
              styleId: "Heading1",
              name: "heading 1",
              type: "paragraph",
              pPr: { outlineLevel: { kind: "heading", level: 0 } },
            },
          ],
        },
      },
      warnings: [],
    };
    const buf = await createDocx(doc);

    const run = async (mode: "direct" | "tracked-changes", reject = false) => {
      const rev = await open(buf);
      const original = blockSummary(rev);
      const b0 = rev.snapshot().blocks[0];
      if (b0 === undefined) throw new Error("Expected first block.");
      expect(
        apply(
          rev,
          [
            {
              id: "op1",
              type: "replaceRange",
              range: {
                type: "textRange",
                story: "main",
                blockId: b0.id,
                startOffset: 0,
                endOffset: b0.text.length,
                selectedTextHash: hashFolioAIBlockText(b0.text),
              },
              replace: "",
            },
          ],
          mode,
        ).skipped,
      ).toEqual([]);
      expect(
        apply(
          rev,
          [{ id: "op2", type: "deleteBlock", blockId: "00000002" }],
          mode,
        ).skipped,
      ).toEqual([]);
      if (mode === "tracked-changes") {
        if (reject) rev.rejectAll();
        else rev.acceptAll();
      }
      return {
        original,
        blocks: blockSummary(rev),
        comments: rev.getComments(),
      };
    };

    const direct = await run("direct");
    const accepted = await run("tracked-changes", false);
    const rejected = await run("tracked-changes", true);

    expect(accepted.blocks).toEqual(direct.blocks);
    expect(accepted.blocks[0]?.kind).toBe(expectedKind);
    expect(accepted.comments.length).toBe(direct.comments.length);
    expect(rejected.blocks).toEqual(rejected.original);
  };

  test("numbered item emptied before final plain paragraph matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
        },
        content: [
          { type: "run", content: [{ type: "text", text: "Numbered item" }] },
        ],
      },
      "paragraph",
    );
  });

  test("bullet item emptied before final plain paragraph matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
        },
        content: [
          { type: "run", content: [{ type: "text", text: "Bullet item" }] },
        ],
      },
      "paragraph",
    );
  });

  test("heading emptied before final plain paragraph matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: { styleId: "Heading1" },
        content: [{ type: "run", content: [{ type: "text", text: "Title" }] }],
      },
      "paragraph",
    );
  });

  test("emptied bullet with a kept bookmark matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
        },
        content: [
          { type: "bookmarkStart", id: 1, name: "bm" },
          { type: "bookmarkEnd", id: 1 },
          { type: "run", content: [{ type: "text", text: "Item" }] },
        ],
      },
      "paragraph",
    );
  });

  test("emptied bullet with a kept point comment matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
        },
        content: [
          { type: "commentRangeStart", id: 5 },
          { type: "commentRangeEnd", id: 5 },
          { type: "commentReference", id: 5 },
          { type: "run", content: [{ type: "text", text: "Item" }] },
        ],
      },
      "listItem",
      [
        {
          id: 5,
          author: "A",
          anchorKind: "point",
          content: [
            {
              type: "paragraph",
              paraId: "00000005",
              content: [
                { type: "run", content: [{ type: "text", text: "Note" }] },
              ],
            },
          ],
        },
      ],
    );
  });
});
