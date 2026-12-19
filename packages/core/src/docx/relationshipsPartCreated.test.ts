/**
 * A package need not carry `word/_rels/document.xml.rels` while its main
 * document points at nothing. A save that gives the document something to
 * point at, a comment say, has to create that part: other readers find the
 * comments only through it.
 */

import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { PACKAGE_RELATIONSHIPS_NAMESPACE_URI } from "./packageRelationshipsRoot";
import { parseRelationships, RELATIONSHIP_TYPES } from "./relsParser";
import { addRelationship, DocxPackageFidelityError } from "./rezip";
import {
  getChildElements,
  getNamespaceUri,
  parseXmlDocument,
} from "./xmlParser";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const COMMENTS_RELATIONSHIP =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const COMMENTS_EXTENDED_RELATIONSHIP =
  "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
const DOCUMENT_RELS = "word/_rels/document.xml.rels";

const documentPackage = async (
  relationships?: string,
): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${HEAD}<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>Hello world</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
  );
  if (relationships !== undefined) zip.set(DOCUMENT_RELS, relationships);
  const bytes = await zip.generate({ compression: "store" });
  return bytes.buffer as ArrayBuffer;
};

const part = async (buffer: ArrayBuffer, path: string) =>
  (await ZipArchive.read(buffer)).entry(path)?.text();

const commented = async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await documentPackage());
  const blockId = reviewer.snapshot().blocks[0]?.id;
  if (blockId === undefined) throw new Error("the fixture has no paragraph");
  const result = reviewer.applyDocumentOperations(
    {
      version: 1,
      mode: "direct",
      operations: [
        {
          id: "comment",
          type: "commentOnBlock",
          blockId,
          quote: "Hello",
          comment: { text: "A note" },
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  expect(result.applied).toHaveLength(1);
  return reviewer;
};

describe("a package whose document has no relationships part", () => {
  test("a new comment is linked from the document it annotates", async () => {
    const saved = await (await commented()).toBuffer();
    const rels = await part(saved, DOCUMENT_RELS);
    expect(rels).toContain(`Type="${COMMENTS_RELATIONSHIP}"`);
    expect(rels).toContain('Target="comments.xml"');
    expect(await part(saved, "word/comments.xml")).toContain("A note");
  });

  test("a reply is linked as well as its comment", async () => {
    const reviewer = await commented();
    const [comment] = reviewer.getComments();
    if (!comment) throw new Error("the comment was not created");
    expect(reviewer.replyTo(comment, { text: "A reply" })).not.toBeNull();
    const saved = await reviewer.toBuffer();
    const rels = await part(saved, DOCUMENT_RELS);
    expect(rels).toContain(`Type="${COMMENTS_RELATIONSHIP}"`);
    expect(rels).toContain(`Type="${COMMENTS_EXTENDED_RELATIONSHIP}"`);
    expect(await part(saved, "word/comments.xml")).toContain("A reply");
  });

  test("adding a relationship creates the part instead of failing", async () => {
    const { buffer, rId } = await addRelationship(await documentPackage(), {
      type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
      target: "https://example.org/",
      targetMode: "External",
    });
    const rels = await part(buffer, DOCUMENT_RELS);
    expect(rels).toContain(`Id="${rId}"`);
    expect(rels).toContain('Target="https://example.org/"');
  });
});

describe("adding a relationship to an existing part", () => {
  const link = {
    type: RELATIONSHIP_TYPES.hyperlink,
    target: "https://example.org/$$?currency=$&value=$'",
    targetMode: "External",
  } as const;

  for (const prefix of ["", "opc:"]) {
    const binding = prefix ? "xmlns:opc" : "xmlns";
    const start = `<${prefix}Relationships ${binding}="${PACKAGE_RELATIONSHIPS_NAMESPACE_URI}"`;
    const end = `</${prefix}Relationships >`;
    const authored = `<${prefix}Relationship Id='rId1' Type='${COMMENTS_RELATIONSHIP}' Target='comments.xml'/>`;
    const comment = "<!-- </Relationships> -->";

    for (const shape of ["empty", "populated"]) {
      test(`preserves the ${shape} ${prefix}Relationships root and literal target`, async () => {
        const original =
          shape === "empty" ? `${start} />` : `${start}>${authored}${end}`;
        const { buffer, rId } = await addRelationship(
          await documentPackage(HEAD + comment + original),
          link,
        );
        const xml = await part(buffer, DOCUMENT_RELS);
        expect(xml).toStartWith(HEAD + comment);
        if (!xml) throw new Error("Missing document relationships");
        expect(rId).toBe(shape === "empty" ? "rId1" : "rId2");
        if (shape === "populated") {
          expect(xml).toContain(authored);
          expect(xml).toEndWith(end);
        }
        const root = parseXmlDocument(xml);
        const added = getChildElements(root).at(-1);
        if (!added) throw new Error("Missing added relationship");
        expect(added.name).toBe(`${prefix}Relationship`);
        expect(getNamespaceUri(added)).toBe(
          PACKAGE_RELATIONSHIPS_NAMESPACE_URI,
        );
        expect(parseRelationships(xml).get(rId)).toEqual({ id: rId, ...link });
      });
    }
  }

  test("requires a package relationships root", async () => {
    const buffer = await documentPackage(`<Relationships xmlns="${W}"/>`);
    await expect(addRelationship(buffer, link)).rejects.toBeInstanceOf(
      DocxPackageFidelityError,
    );
  });
});

test("the save paths read a relationships part to add to only through one reader", () => {
  for (const file of ["rezip.ts", "selectiveSave.ts"]) {
    const source = readFileSync(resolve(import.meta.dir, file), "utf8");
    const direct = [
      ...source.matchAll(
        /\.entry\(\s*(?:relsPath|"word\/_rels\/document\.xml\.rels")\s*\)/gu,
      ),
    ];
    // `readRelsOrStub` is the one place that reads one, in rezip.ts.
    expect(direct.length, file).toBe(file === "rezip.ts" ? 1 : 0);
  }
});
