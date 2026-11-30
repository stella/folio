/**
 * Undoing a deletion of blocks that draw text boxes.
 *
 * The projection lists a text box's paragraphs with the block that draws
 * them. When an edit replaced that block, the incremental paragraph index
 * still answered for the box's paragraphs with their old slots, so the undo
 * that restores the block looked one up and failed on a slot the projection
 * no longer had.
 */
import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

const VML = "urn:schemas-microsoft-com:vml";

const BODY =
  "<w:p><w:r><w:t>Before</w:t></w:r></w:p>" +
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
  "<w:p><w:r><w:t>Cell</w:t></w:r>" +
  `<w:r><w:pict xmlns:v="${VML}"><v:shape style="width:100pt;height:40pt">` +
  "<v:textbox><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p>" +
  "</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>" +
  "</w:tc></w:tr></w:tbl>" +
  "<w:p><w:r><w:t>After</w:t></w:r></w:p>";

const tablePackage = async () => {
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

test("deleting a table whose cell draws a text box undoes exactly", async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    (await tablePackage()).slice().buffer,
    { author: "Reviewer" },
  );
  const before = reviewer.getContent();
  const cell = before.find(({ text }) => text.startsWith("Cell"));
  expect(cell).toBeDefined();
  const applied = reviewer.applyDocumentOperations(
    {
      version: 1,
      mode: "direct",
      operations: [
        { id: "delete", type: "deleteTable", blockId: cell?.id ?? "" },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  expect(applied.applied.map(({ id }) => id)).toEqual(["delete"]);
  expect(
    reviewer.getContent().some(({ text }) => text.startsWith("Cell")),
  ).toBe(false);
  const handle = applied.undoHandle;
  expect(handle).toBeDefined();
  if (handle === undefined || handle === null) return;
  expect(reviewer.undoDocumentOperations(handle).status).toBe("undone");
  expect(reviewer.getContent()).toEqual(before);
});
