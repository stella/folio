/**
 * A VML text box is kept through a full repack whatever shape draws it.
 *
 * The text-box enrichment rebuilds a sized VML text box as an editable
 * shape; the run parser keeps any other `w:pict` verbatim. A text box drawn
 * in a `v:rect`, `v:roundrect` or `v:oval` (not only a `v:shape`), or one
 * whose shape states no size, was claimed by neither and its words were
 * lost on the next full save.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { fromMarkdown } from "../markdown/fromMarkdown";
import { parseDocx } from "./parser";
import { createDocx } from "./rezip";

const VML = "urn:schemas-microsoft-com:vml";

const pictParagraph = (host: string, style: string) =>
  `<w:p><w:r><w:pict xmlns:v="${VML}"><v:${host} style="${style}">` +
  "<v:textbox><w:txbxContent><w:p><w:r><w:t>Boxed words</w:t></w:r></w:p>" +
  `</w:txbxContent></v:textbox></v:${host}></w:pict></w:r>` +
  "<w:r><w:t>Body words</w:t></w:r></w:p>";

const packageWith = async (paragraph: string) => {
  const zip = await ZipArchive.read(await createDocx(fromMarkdown("Body")));
  const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
  const start = xml.search(/<w:p[ >]/u);
  const end = xml.indexOf("</w:p>", start) + "</w:p>".length;
  expect(start).toBeGreaterThan(0);
  zip.set(
    "word/document.xml",
    `${xml.slice(0, start)}${paragraph}${xml.slice(end)}`,
  );
  return await zip.generate();
};

const documentXml = async (bytes: ArrayBuffer | Uint8Array) =>
  (await (
    await ZipArchive.read(new Uint8Array(bytes))
  )
    .entry("word/document.xml")
    ?.text()) ?? "";

describe("a VML text box survives a full repack", () => {
  for (const host of ["shape", "rect", "roundrect", "oval"])
    for (const [label, style] of [
      ["sized", "width:200pt;height:40pt"],
      ["unsized", "position:absolute"],
    ] as const)
      test(`drawn in v:${host}, ${label}`, async () => {
        const source = await packageWith(pictParagraph(host, style));
        const parsed = await parseDocx(source.slice().buffer);
        const saved = await documentXml(await createDocx(parsed));
        expect(saved).toContain("Boxed words");
        expect(saved).toContain("Body words");
        expect(saved.split("Boxed words").length - 1).toBe(1);
      });
});
