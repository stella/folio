/**
 * Undo and redo of an edit around a locked content control.
 *
 * The locks judge an edit when it is made. Undo restores a document the
 * session held before it, and redo applies again the edit they admitted on
 * the same document, so neither is judged as a new edit: the undo of a
 * suggested deletion of a table row holding a locked control was refused as
 * a change "inside a content control whose w:lock is contentLocked".
 */
import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

const lockedCell =
  '<w:p><w:r><w:t xml:space="preserve">Fixed </w:t></w:r>' +
  '<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/><w:id w:val="7"/></w:sdtPr>' +
  "<w:sdtContent><w:r><w:t>clause</w:t></w:r></w:sdtContent></w:sdt></w:p>";

const BODY =
  "<w:p><w:r><w:t>Before</w:t></w:r></w:p>" +
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
  "<w:tr><w:tc><w:p><w:r><w:t>Kept row</w:t></w:r></w:p></w:tc></w:tr>" +
  `<w:tr><w:tc>${lockedCell}</w:tc></w:tr>` +
  "</w:tbl>" +
  "<w:p><w:r><w:t>After</w:t></w:r></w:p>";

const lockedPackage = async () => {
  const zip = await ZipArchive.read(await createDocx(fromMarkdown("Body")));
  const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
  const start = xml.search(/<w:p[ >]/u);
  const end = xml.indexOf("</w:p>", start) + "</w:p>".length;
  expect(start).toBeGreaterThan(0);
  zip.set(
    "word/document.xml",
    `${xml.slice(0, start)}${BODY}${xml.slice(end)}`,
  );
  return (await prepareCanonicalDocxInput(await zip.generate())).unwrap();
};

for (const mode of ["suggested"] as const)
  test(`a ${mode} deletion of a row holding a locked control undoes`, async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      (await lockedPackage()).slice().buffer,
      { author: "Reviewer" },
    );
    const before = reviewer.getContent();
    const row = before.find(({ text }) => text.startsWith("Fixed"));
    expect(row).toBeDefined();
    const applied = reviewer.applyDocumentOperations(
      {
        version: 1,
        mode,
        operations: [
          { id: "row", type: "deleteTableRow", blockId: row?.id ?? "" },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(applied.applied.map(({ id }) => id)).toEqual(["row"]);
    const after = reviewer.getContent();
    const handle = applied.undoHandle;
    expect(handle).toBeDefined();
    if (handle === undefined || handle === null) return;
    expect(reviewer.undoDocumentOperations(handle).status).toBe("undone");
    expect(reviewer.getContent()).toEqual(before);
    expect(after).not.toEqual(before);
  });
