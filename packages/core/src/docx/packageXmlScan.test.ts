import { expect, spyOn, test } from "bun:test";

import * as xmlReader from "@stll/docx-core/xml";
import { FOLIO_XML_RESOURCE_LIMITS } from "@stll/docx-core/xml/limits";
import { ZipArchive } from "@stll/docx-core/zip";

import { scanPackageXml } from "./packageXmlScan";
import { parseDocx } from "./parser";
import * as xmlParser from "./xmlParser";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";

const CONTENT_TYPES = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
const PACKAGE_RELS = `<Relationships xmlns="${RELATIONSHIPS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;

type XmlFunction = {
  [Name in keyof typeof xmlReader]: (typeof xmlReader)[Name] extends (
    ...args: never[]
  ) => unknown
    ? Name
    : never;
}[keyof typeof xmlReader];

/** Every function of the reader: those that walk the XML they are given, and those that do not. */
const XML_FUNCTIONS = {
  readXml: "walks",
  parseStreamingXml: "walks",
  parseStreamingXmlWithSourceRanges: "walks",
  parseStreamingXmlWithIdentityVisitor: "walks",
  scanStreamingXmlElements: "walks",
  scanStreamingXmlNumericIdAttributes: "walks",
  rewriteStreamingXmlAttributes: "walks",
  rewriteStreamingXmlDecimalAttributes: "walks",
  repairMissingDrawingNamespace: "walks",
  wellFormedXmlIssue: "walks",
  wellFormedXmlIssues: "walks",
  getXmlSourceRange: "looks up",
  // These walk only a part whose text holds a reference in question.
  malformedXmlReferenceError: "looks up",
  mayReadDifferentlyTolerant: "looks up",
} as const satisfies Record<XmlFunction, "walks" | "looks up">;

const isXmlFunction = (name: string): name is XmlFunction =>
  Object.hasOwn(XML_FUNCTIONS, name);

/** Counts the characters the reader walks until `stop`. */
const countXmlWalks = () => {
  const spies = Object.keys(XML_FUNCTIONS)
    .filter(isXmlFunction)
    .filter((name) => XML_FUNCTIONS[name] === "walks")
    .map((name) => spyOn(xmlReader, name));
  return {
    stop: (): number => {
      let characters = 0;
      for (const spy of spies) {
        for (const [xml] of spy.mock.calls) characters += String(xml).length;
        spy.mockRestore();
      }
      return characters;
    },
  };
};

/** Characters the XML reader walks to open `body`, per character of the package. */
const readsPerCharacter = async (body: string): Promise<number> => {
  const parts = {
    "[Content_Types].xml": CONTENT_TYPES,
    "_rels/.rels": PACKAGE_RELS,
    "word/document.xml": `<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="${MC}"><w:body>${body}</w:body></w:document>`,
  };
  const archive = new ZipArchive();
  for (const [name, text] of Object.entries(parts)) archive.set(name, text);
  const bytes = await archive.generate();
  const walks = countXmlWalks();
  let characters = 0;
  try {
    await parseDocx(bytes, { preloadFonts: false });
  } finally {
    characters = walks.stop();
  }
  return characters / Object.values(parts).join("").length;
};

const repeat = (paragraph: (id: number, hex: string) => string): string =>
  Array.from({ length: 500 }, (_, index) =>
    paragraph(
      index + 1,
      (index + 1).toString(16).toUpperCase().padStart(8, "0"),
    ),
  ).join("");

test.each([
  [
    "every paragraph named",
    repeat(
      (id, hex) =>
        `<w:p w14:paraId="${hex}"><w:bookmarkStart w:id="${id}" w:name="b${id}"/><w:r><w:t>Paragraph ${id}</w:t></w:r><w:bookmarkEnd w:id="${id}"/></w:p>`,
    ),
  ],
  [
    "alternate content",
    repeat(
      (_, hex) =>
        `<mc:AlternateContent><mc:Choice Requires="w14"><w:p w14:paraId="${hex}"/></mc:Choice><mc:Fallback><w:p w14:paraId="${hex}"/></mc:Fallback></mc:AlternateContent>`,
    ),
  ],
  [
    "no paragraph named",
    repeat((id) => `<w:p><w:r><w:t>${id}</w:t></w:r></w:p>`),
  ],
  [
    "unnamed paragraphs in cells",
    `<w:tbl>${repeat((id) => `<w:tr><w:tc><w:p><w:r><w:t>${id}</w:t></w:r></w:p></w:tc></w:tr>`)}</w:tbl>`,
  ],
])("opening reads the main part once: %s", async (_name, body) => {
  // The rest is the package's small parts.
  expect(await readsPerCharacter(body)).toBeLessThan(1.1);
});

/** Direct children the branch rule is shown while `body` is read. */
const childrenShownToTheRule = (body: string): number => {
  const rule = spyOn(xmlParser, "selectAlternateContentBranch");
  try {
    scanPackageXml(
      new Map([
        [
          "word/document.xml",
          `<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="${MC}">${body}</w:document>`,
        ],
      ]),
      null,
    );
    return rule.mock.calls.reduce(
      (total, [alternative]) => total + (alternative.elements?.length ?? 0),
      0,
    );
  } finally {
    rule.mockRestore();
  }
};

test("the branch of an alternative is chosen once, however many children hold ids", () => {
  const children = repeat(
    (id, hex) =>
      `<w:p w14:paraId="${hex}"/><w:bookmarkStart w:id="${id}" w:name="b${id}"/>`,
  );
  expect(
    childrenShownToTheRule(
      `<mc:AlternateContent>${children}</mc:AlternateContent>`,
    ),
  ).toBe(1000);
});

test("nested alternatives are each chosen once", () => {
  // Two elements each, inside the root and around the innermost bookmark.
  const depth = Math.floor((FOLIO_XML_RESOURCE_LIMITS.maxDepth - 2) / 2);
  expect(depth).toBeGreaterThan(10);
  const nested = `${`<mc:AlternateContent><mc:Choice Requires="w14"><w:bookmarkStart w:id="1" w:name="b"/>`.repeat(depth)}${"</mc:Choice></mc:AlternateContent>".repeat(depth)}`;
  expect(childrenShownToTheRule(nested)).toBe(depth);
});
