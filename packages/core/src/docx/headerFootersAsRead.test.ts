import { panic } from "better-result";
import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { parseDocx } from "./parser";
import { repackDocx } from "./rezip";

const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const EMPTY_INSERTION = `<w:ins w:id="9" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"/>`;
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
/** Markup a serialized header would write with other root declarations. */
const HEADER = `<w:hdr xmlns:w="${WML}" xmlns:w14="${W14}"><w:p w14:paraId="40000001" w14:textId="40000001"><w:r><w:t>Head</w:t></w:r>${EMPTY_INSERTION}</w:p></w:hdr>`;

const headerPackage = async (): Promise<Uint8Array> => {
  const zip = await ZipArchive.read(
    await buildRawPackage({
      body:
        `<w:p><w:r><w:t>Body</w:t></w:r></w:p>` +
        SECTION(`<w:headerReference w:type="default" r:id="rIdHeader"/>`),
      styles: null,
      parts: [
        {
          path: "word/header1.xml",
          contentType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
          relationshipType: "header",
          relationshipId: "rIdHeader",
          body: HEADER,
        },
      ],
    }),
  );
  zip.set("word/header1.xml", HEADER);
  return zip.generate();
};

const headerXml = async (buffer: ArrayBuffer | Uint8Array) =>
  (await (await ZipArchive.read(buffer)).entry("word/header1.xml")?.text()) ??
  panic("Expected the header part");

const parse = (bytes: Uint8Array) =>
  parseDocx(bytes.slice().buffer, { preloadFonts: false });

// Each read model is parsed on its own, so a part matches it by content, as
// a save's export copy of the model does, never by identity.
test("a repack writes a header still holding its read model as the source did", async () => {
  const bytes = await headerPackage();
  const [document, read] = await Promise.all([parse(bytes), parse(bytes)]);
  const saved = await repackDocx(document, {
    headerFootersAsRead: new Map(read.package.headers),
  });
  expect(await headerXml(saved)).toBe(HEADER);
});

// A save pass may change a part in place (a watermark's image relationship
// rebound, say); the part is compared when it is written.
test("a repack writes a header changed in place from the model", async () => {
  const bytes = await headerPackage();
  const [document, read] = await Promise.all([parse(bytes), parse(bytes)]);
  const paragraph = document.package.headers?.get("rIdHeader")?.content.at(0);
  const run = paragraph?.type === "paragraph" ? paragraph.content.at(0) : null;
  const text = run?.type === "run" ? run.content.at(0) : null;
  if (text?.type !== "text") return panic("Expected the header's text");
  text.text = "Changed";
  const saved = await headerXml(
    await repackDocx(document, {
      headerFootersAsRead: new Map(read.package.headers),
    }),
  );
  expect(saved).not.toBe(HEADER);
  expect(saved).toContain("mc:Ignorable");
});
