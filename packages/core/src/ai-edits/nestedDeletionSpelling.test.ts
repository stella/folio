import { panic } from "better-result";
import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION as version,
  type FolioDocumentOperationBatch,
} from "../document-operations";
import {
  control,
  documentXml,
  field,
  link,
  misspelledText,
  NAMESPACES,
  packageOf,
  revision,
  run,
  tag,
  TARGET,
  wholeField,
} from "../docx/__tests__/deletedTextSpelling";
import { parseParagraph } from "../docx/paragraphParser";
import { serializeParagraph } from "../docx/serializer/paragraphSerializer";
import { parseXml } from "../docx/xmlParser";
import { FolioDocxReviewer } from "./headless";

const kept = run("kept ");
const marked = run("inserted ");
const both = kept + revision("ins", marked);
const wrappers = {
  plain: both,
  "insertion around hyperlink": kept + revision("ins", link(marked)),
  hyperlink: link(both),
  "content control": control(both),
  "smart tag": tag(both),
  "simple field": field(both),
  "content control(hyperlink)": control(link(both)),
  "hyperlink(content control)": link(control(both)),
  "content control(smart tag)": control(tag(both)),
  "smart tag(hyperlink)": tag(link(both)),
  "hyperlink(smart tag)": link(tag(both)),
  "content control(smart tag(hyperlink))": control(tag(link(both))),
  "complex field code": control(kept + revision("ins", wholeField(marked))),
};
type Place = "body" | "cell" | "note";
const fixture = async (place: Place, content: string) => {
  const zip = await ZipArchive.read(await packageOf(null));
  const paragraphs =
    '<w:p w14:paraId="' +
    TARGET +
    '">' +
    run("One ") +
    content +
    run("after") +
    '</w:p><w:p w14:paraId="10000002">' +
    run("End") +
    "</w:p>";
  let body = paragraphs;
  if (place === "cell")
    body =
      '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
      paragraphs +
      "</w:tc></w:tr></w:tbl><w:p/>";
  if (place === "note") {
    body = '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
    zip.set(
      "word/footnotes.xml",
      "<w:footnotes " +
        NAMESPACES +
        '><w:footnote w:id="1">' +
        paragraphs +
        "</w:footnote></w:footnotes>",
    );
    for (const [path, end, extra] of [
      [
        "word/_rels/document.xml.rels",
        "</Relationships>",
        '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
      ],
      [
        "[Content_Types].xml",
        "</Types>",
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
      ],
    ] as const) {
      const xml = (await zip.entry(path)?.text()) ?? panic("missing part");
      zip.set(path, xml.replace(end, extra + end));
    }
  }
  zip.set(
    "word/document.xml",
    "<w:document " + NAMESPACES + "><w:body>" + body + "</w:body></w:document>",
  );
  return (await zip.generate()).slice().buffer;
};

for (const place of ["body", "cell", "note"] as const) {
  const part = place === "note" ? "word/footnotes.xml" : "word/document.xml";
  const read = async (bytes: ArrayBuffer) =>
    (await ZipArchive.read(bytes)).entry(part)?.text() ??
    panic("missing story");
  for (const [name, markup] of Object.entries(wrappers)) {
    for (const how of ["block", "words"] as const) {
      test(`${place} ${name} ${how}`, async () => {
        const reviewer = await FolioDocxReviewer.fromBuffer(
          await fixture(place, markup),
          { author: "Reviewer" },
        );
        const batch: FolioDocumentOperationBatch = {
          version,
          mode: "tracked-changes",
          operations: [
            how === "block"
              ? { id: "b", type: "deleteBlock", blockId: TARGET }
              : {
                  id: "b",
                  type: "replaceInBlock",
                  blockId: TARGET,
                  find: "inserted ",
                  replace: "",
                },
          ],
        };
        const story = { type: "footnote", noteId: 1 } as const;
        const result =
          place === "note"
            ? reviewer.applyDocumentOperationsToStory({
                story,
                snapshot:
                  reviewer.snapshotStory(story) ?? panic("missing note"),
                batch,
                undefinedReferences: "refuse",
              })
            : reviewer.applyDocumentOperations(batch, {
                snapshot: reviewer.snapshot(),
                undefinedReferences: "refuse",
              });
        if (
          how === "words" &&
          (name === "simple field" || name === "hyperlink(smart tag)")
        ) {
          expect(result.skipped.map((s) => s.reason)).toEqual([
            name === "simple field" ? "unsupportedBlock" : "missingFind",
          ]);
          expect(
            reviewer.getChanges().some((c) => c.author === "Reviewer"),
          ).toBe(false);
          return;
        }
        expect(result.skipped).toEqual([]);
        const bytes = await reviewer.toBuffer();
        const xml = await read(bytes);
        expect(misspelledText(xml)).toEqual([]);
        if (
          how === "block" &&
          (name === "complex field code" || name === "simple field")
        )
          expect(xml).toContain("<w:delInstrText");
        const reopen = () => FolioDocxReviewer.fromBuffer(bytes);
        const again = await reopen();
        const changes = again.getChanges();
        const insertion =
          changes.find((c) => c.type === "insertion") ??
          panic("missing insertion");
        expect(insertion.text).toBe("inserted ");
        const deletions = changes.filter((c) => c.author === "Reviewer");
        expect(
          deletions.some(
            (c) => c.type === "deletion" && c.text.includes("inserted "),
          ),
        ).toBe(true);
        expect(await read(await again.toBuffer())).toBe(xml);
        again.acceptAll();
        const accepted = await read(await again.toBuffer());
        expect(accepted).not.toContain("inserted ");
        expect(accepted.includes("kept ")).toBe(how === "words");
        const reject = await reopen();
        reject.rejectAll();
        const rejected = await read(await reject.toBuffer());
        expect(rejected).toContain("kept ");
        expect(rejected).not.toContain("inserted ");
        expect(misspelledText(rejected)).toEqual([]);
        const undo = await reopen();
        undo.rejectChanges(deletions);
        const undone = await read(await undo.toBuffer());
        expect(undone).toMatch(/<w:t[^>]*>inserted </u);
        expect(misspelledText(undone)).toEqual([]);
        expect(undo.getChanges().map((c) => [c.type, c.text])).toEqual([
          ["insertion", "inserted "],
        ]);
        if (
          how === "block" &&
          (name === "complex field code" || name === "simple field")
        )
          expect(undone).toContain("<w:instrText");
        const remove = await reopen();
        for (const deletion of deletions) remove.acceptChange(deletion);
        expect(await read(await remove.toBuffer())).not.toContain("inserted ");
        const keep = await reopen();
        expect(keep.acceptChange(insertion)).toBe(true);
        const pending = await read(await keep.toBuffer());
        expect(pending).not.toMatch(/<w:ins\b/u);
        expect(pending).toMatch(/<w:delText[^>]*>[^<]*inserted /u);
        expect(misspelledText(pending)).toEqual([]);
      });
    }
  }
}

for (const outer of ["moveFrom", "del"] as const) {
  test(`an insertion inside a ${outer} keeps the inner author's deletion`, () => {
    const inner = revision(
      "del",
      "<w:r><w:delText>gone</w:delText></w:r>",
      "Third",
    ).replace('"901"', '"903"');
    const addition = revision("ins", marked + inner, "Second").replace(
      '"901"',
      '"902"',
    );
    const xml = `<w:p ${NAMESPACES}>${revision(outer, control(addition))}</w:p>`;
    const roundTrip = (source: string) =>
      serializeParagraph(
        parseParagraph(
          parseXml(source).elements?.[0] ?? panic("missing paragraph"),
          null,
          null,
          null,
        ),
      );
    const result = roundTrip(xml);
    expect(result).toContain("<w:delText>gone</w:delText>");
    expect(result).toContain(
      outer === "del"
        ? '<w:delText xml:space="preserve">inserted '
        : '<w:t xml:space="preserve">inserted ',
    );
    expect(roundTrip(result.replace("<w:p>", `<w:p ${NAMESPACES}>`))).toBe(
      result,
    );
  });
}

for (const move of ["moveFrom", "moveTo"] as const) {
  for (const [name, markup] of Object.entries(wrappers)) {
    test(`deleting the paragraph containing ${move} in ${name}`, async () => {
      const source = markup
        .replaceAll("w:ins ", `w:${move} `)
        .replaceAll("</w:ins>", `</w:${move}>`);
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await fixture("body", source),
        { author: "Reviewer" },
      );
      const result = reviewer.applyDocumentOperations(
        {
          version,
          mode: "tracked-changes",
          operations: [{ id: "b", type: "deleteBlock", blockId: TARGET }],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      const bytes = await reviewer.toBuffer();
      const xml = await documentXml(bytes);
      const again = await FolioDocxReviewer.fromBuffer(bytes);
      expect(result.skipped).toEqual([]);
      expect(
        again
          .getChanges()
          .some((c) => c.author === "Author" && c.text === "inserted "),
      ).toBe(true);
      expect(await documentXml(await again.toBuffer())).toBe(xml);
      expect(misspelledText(xml)).toEqual([]);
    });
  }
}
