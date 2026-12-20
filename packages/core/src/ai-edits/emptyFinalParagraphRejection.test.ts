/**
 * Rejecting an inserted, empty paragraph that ends its container removes it,
 * alone or with every other change, whichever container it ends, and what was
 * saved and reopened decides the same way.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { parseDocx } from "../docx/parser";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";
import type { BlockContent, Document } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NAMESPACES = `xmlns:w="${W}" xmlns:w14="${W14}" xmlns:r="${R}"`;
const STAMP = 'w:author="Author" w:date="2024-01-01T00:00:00Z"';

const paragraph = (paraId: string, text: string, inside = "") =>
  `<w:p w14:paraId="${paraId}">${text === "" ? "" : `<w:r><w:t>${text}</w:t></w:r>`}${inside}</w:p>`;
const KEPT = paragraph("10000001", "Kept");
/** The kept paragraph and, after it, an inserted empty one. */
const ENDING = `${KEPT}<w:p w14:paraId="10000002"><w:pPr><w:rPr><w:ins w:id="7" ${STAMP}/></w:rPr></w:pPr></w:p>`;
const OPENING = `<w:p w14:paraId="10000003"><w:r><w:t>Opening</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:ins w:id="9" ${STAMP}><w:r><w:t> added</w:t></w:r></w:ins></w:p>`;
const PLAIN = paragraph("10000004", "Plain");

const CONTAINERS = ["body", "control", "footnote", "header", "cell"] as const;
type Container = (typeof CONTAINERS)[number];

const bodyOf = (container: Container): string => {
  switch (container) {
    case "body":
      return OPENING + ENDING;
    case "control":
      return `${OPENING}<w:sdt><w:sdtPr><w:id w:val="70"/></w:sdtPr><w:sdtContent>${ENDING}</w:sdtContent></w:sdt>`;
    case "cell":
      return `${OPENING}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${ENDING}</w:tc></w:tr></w:tbl>${paragraph("10000005", "Closing")}`;
    case "footnote":
    case "header":
      return OPENING;
    default:
      return container satisfies never;
  }
};

const createDocx = async (container: Container): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  const part = (name: string, type: string) =>
    `<Override PartName="/word/${name}.xml" ContentType="${CONTENT_TYPE}.${type}+xml"/>`;
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      part("document", "document.main") +
      part("footnotes", "footnotes") +
      part("header1", "header") +
      `</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">` +
      `<Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${XML_DECLARATION}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">` +
      `<Relationship Id="rId1" Type="${R}/footnotes" Target="footnotes.xml"/>` +
      `<Relationship Id="rId2" Type="${R}/header" Target="header1.xml"/></Relationships>`,
  );
  zip.set(
    "word/footnotes.xml",
    `${XML_DECLARATION}<w:footnotes ${NAMESPACES}><w:footnote w:id="1">${container === "footnote" ? ENDING : PLAIN}</w:footnote></w:footnotes>`,
  );
  zip.set(
    "word/header1.xml",
    `${XML_DECLARATION}<w:hdr ${NAMESPACES}>${container === "header" ? ENDING : paragraph("10000006", "Header")}</w:hdr>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document ${NAMESPACES}><w:body>${bodyOf(container)}` +
      `<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

const blocksIn = (
  container: Container,
  { package: { document, footnotes, headers } }: Document,
): readonly BlockContent[] | undefined => {
  const second = document.content.at(1);
  switch (container) {
    case "body":
      return document.content.slice(1);
    case "control":
      return second?.type === "blockSdt" ? second.content : undefined;
    case "cell":
      return second?.type === "table"
        ? second.rows.at(0)?.cells.at(0)?.content
        : undefined;
    case "footnote":
      return footnotes?.find(({ id }) => id === 1)?.content;
    case "header":
      return headers?.values().next().value?.content;
    default:
      return container satisfies never;
  }
};

/** The container's paragraph ids, with a star for a pending mark. */
const paragraphsIn = async (container: Container, bytes: ArrayBuffer) => {
  const document = await parseDocx(bytes, {
    preloadFonts: false,
    detectVariables: false,
  });
  const blocks =
    blocksIn(container, document) ?? panic("The container is gone.");
  return blocks.map((block) =>
    block.type === "paragraph"
      ? `${String(block.paraId)}${block.pPrMark === undefined ? "" : "*"}`
      : block.type,
  );
};

const open = (bytes: ArrayBuffer) => FolioDocxReviewer.fromBuffer(bytes);

describe("rejecting an inserted empty paragraph that ends its container", () => {
  for (const container of CONTAINERS) {
    test(`every change is rejected with it: ${container}`, async () => {
      const bytes = await createDocx(container);
      expect(await paragraphsIn(container, bytes)).toEqual([
        "10000001",
        "10000002*",
      ]);
      const saved = await (await open(bytes)).toBuffer();
      for (const opened of [bytes, saved]) {
        const reviewer = await open(opened);
        expect(reviewer.rejectAll().skipped).toEqual([]);
        expect(reviewer.getChanges()).toEqual([]);
        const rejected = await reviewer.toBuffer();
        expect(await paragraphsIn(container, rejected)).toEqual(["10000001"]);
        expect((await open(rejected)).getChanges()).toEqual([]);
      }
    });

    test(`accepting every change keeps it: ${container}`, async () => {
      const reviewer = await open(await createDocx(container));
      expect(reviewer.acceptAll().skipped).toEqual([]);
      expect(await paragraphsIn(container, await reviewer.toBuffer())).toEqual([
        "10000001",
        "10000002",
      ]);
    });
  }

  for (const container of ["body", "control", "cell"] as const)
    test(`it is rejected alone, leaving the others pending: ${container}`, async () => {
      const reviewer = await open(await createDocx(container));
      expect(reviewer.rejectChange(7)).toBe(true);
      expect(reviewer.getChanges().map(({ id }) => id)).toEqual([9]);
      expect(await paragraphsIn(container, await reviewer.toBuffer())).toEqual([
        "10000001",
      ]);
    });
});
