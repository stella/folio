/**
 * Paragraph insertions a batch names in `cellInsertions` land inside the cell
 * of the paragraph they name, as a cell that gains a paragraph needs, rather
 * than beside the outermost table, where every other insertion a cell's
 * paragraph names lands. Two such insertions in different cells each stay in
 * their own cell, in either batch order and in every mode.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIEditApplyMode } from "./types";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const paragraph = (text: string) =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph(text)}</w:tc>`;

const DELETED = 'w:id="90" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"';

/** A one-row nested table whose row is a pending deletion. */
const DELETED_NESTED_TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr><w:trPr><w:del ${DELETED}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>` +
  `<w:p><w:pPr><w:rPr><w:del ${DELETED}/></w:rPr></w:pPr><w:del ${DELETED}><w:r><w:delText>Nested</w:delText></w:r></w:del></w:p>` +
  "</w:tc></w:tr></w:tbl>";

const fixture = async (nested = false): Promise<ArrayBuffer> => {
  const rows = ["Zero", "One", "Two"]
    .map((text) =>
      nested && text === "One"
        ? `<w:tr>${cell(`Term ${text}`)}<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${DELETED_NESTED_TABLE}${paragraph(text)}</w:tc></w:tr>`
        : `<w:tr>${cell(`Term ${text}`)}${cell(text)}</w:tr>`,
    )
    .join("");
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MAIN}.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${HEAD}<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>${paragraph("End.")}<w:sectPr/></w:body></w:document>`,
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

/** Each row's cells, each as its paragraphs' text. */
const rowsOf = async (reviewer: FolioDocxReviewer): Promise<string[][][]> => {
  const xml =
    (await (
      await ZipArchive.read(await reviewer.toBuffer())
    )
      .entry("word/document.xml")
      ?.text()) ?? "";
  return [...xml.matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/g)].map(([row]) =>
    [...row.matchAll(/<w:tc[ >][\s\S]*?<\/w:tc>/g)].map(([tableCell]) =>
      [...tableCell.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map(([p]) =>
        [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)]
          .map(([, text]) => text)
          .join(""),
      ),
    ),
  );
};

const MODES = [
  "direct",
  "tracked-changes",
] as const satisfies readonly FolioAIEditApplyMode[];

describe.each(MODES)("cell insertions, %s", (mode) => {
  test.each([
    ["in order", ["zero", "one"]],
    ["reversed", ["one", "zero"]],
  ] as const)(
    "two cells gaining a paragraph each keep them, %s",
    async (_, order) => {
      const reviewer = await FolioDocxReviewer.fromBuffer(await fixture());
      const story = { type: "main" } as const;
      const snapshot = reviewer.snapshotStory(story);
      if (!snapshot) throw new Error("no main story");
      const idOf = (text: string) => {
        const block = snapshot.blocks.find(
          (candidate) => "text" in candidate && candidate.text === text,
        );
        if (!block) throw new Error(`no block "${text}"`);
        return block.id;
      };
      const operations = {
        zero: {
          id: "zero",
          type: "insertAfterBlock",
          blockId: idOf("Zero"),
          text: "(a) Zero limb",
        },
        one: {
          id: "one",
          type: "insertBeforeBlock",
          blockId: idOf("One"),
          text: "(a) One lead",
        },
      } as const;
      const result = reviewer.applyDocumentOperationsToStory({
        story,
        snapshot,
        batch: {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: order.map((key) => operations[key]),
        },
        cellInsertions: new Set(["zero", "one"]),
        undefinedReferences: "keep",
      });
      expect(result.skipped).toEqual([]);
      if (mode === "tracked-changes") reviewer.acceptAll();
      expect(await rowsOf(reviewer)).toEqual([
        [["Term Zero"], ["Zero", "(a) Zero limb"]],
        [["Term One"], ["(a) One lead", "One"]],
        [["Term Two"], ["Two"]],
      ]);
    },
  );
});

const idIn = (reviewer: FolioDocxReviewer, text: string): string => {
  const block = reviewer
    .snapshotStory({ type: "main" })
    ?.blocks.find(
      (candidate) => "text" in candidate && candidate.text === text,
    );
  if (!block) throw new Error(`no block "${text}"`);
  return block.id;
};

test("insertions before a paragraph after a pending-deleted nested table stay in the cell", async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await fixture(true));
  const story = { type: "main" } as const;
  const snapshot = reviewer.snapshotStory(story);
  if (!snapshot) throw new Error("no main story");
  const blockId = idIn(reviewer, "One");
  const result = reviewer.applyDocumentOperationsToStory({
    story,
    snapshot,
    batch: {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        { id: "first", type: "insertBeforeBlock", blockId, text: "(a) First" },
        {
          id: "second",
          type: "insertBeforeBlock",
          blockId,
          text: "(b) Second",
        },
      ],
    },
    cellInsertions: new Set(["first", "second"]),
    undefinedReferences: "keep",
  });
  expect(result.skipped).toEqual([]);
  reviewer.acceptAll();
  expect(await rowsOf(reviewer)).toEqual([
    [["Term Zero"], ["Zero"]],
    [["Term One"], ["(a) First", "(b) Second", "One"]],
    [["Term Two"], ["Two"]],
  ]);
});

test("a suggested batch refuses an insertion named to stay in its cell", async () => {
  // A suggestion's record keeps the operation and its anchor, not the cell
  // placement, so a restaged suggestion could not keep it.
  const reviewer = await FolioDocxReviewer.fromBuffer(await fixture());
  const story = { type: "main" } as const;
  const snapshot = reviewer.snapshotStory(story);
  if (!snapshot) throw new Error("no main story");
  const result = reviewer.applyDocumentOperationsToStory({
    story,
    snapshot,
    batch: {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "suggested",
      operations: [
        {
          id: "zero",
          type: "insertAfterBlock",
          blockId: idIn(reviewer, "Zero"),
          text: "(a) Zero limb",
        },
      ],
    },
    cellInsertions: new Set(["zero"]),
    undefinedReferences: "keep",
  });
  expect(result.skipped).toEqual([
    expect.objectContaining({ id: "zero", reason: "unsupportedMode" }),
  ]);
});
