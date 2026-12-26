/**
 * A save keeps a foreign namespace's declaration single.
 *
 * A prefix that two parts bind to different namespaces is renumbered for one
 * of them across the document, so a part replayed from its source meets a
 * prefix its kept root does not bind. Every edited paragraph using it then
 * needs the declaration; it goes once on the kept root, never once per
 * paragraph, whatever the namespace's width. The root keeps every byte it had
 * apart from what it gains.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { foreignAttributesOf } from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W_NAMESPACE =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MC_NAMESPACE =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";
const BODY_NAMESPACE = "urn:example:body";
const HEADER_PART = "word/header1.xml";

type Shape = { width: number; paragraphs: number };

/** A namespace name `width` characters long. */
const wideNamespace = (width: number): string =>
  `urn:example:${"n".repeat(Math.max(1, width))}`;

const headerRoot = (namespace: string): string =>
  `<w:hdr xmlns:w="${W_NAMESPACE}" xmlns:x="${namespace}" xmlns:mc="${MC_NAMESPACE}" mc:Ignorable="x">`;

const sourceHeader = ({ width, paragraphs }: Shape): string =>
  XML_DECLARATION +
  headerRoot(wideNamespace(width)) +
  Array.from(
    { length: paragraphs },
    (_, index) => `<w:p x:fa="${index}"><w:r><w:t>h${index}</w:t></w:r></w:p>`,
  ).join("") +
  "</w:hdr>";

const packageWith = async (shape: Shape): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  // The body binds the same prefix to another namespace, so the header's is
  // renumbered across the document.
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document xmlns:w="${W_NAMESPACE}" xmlns:r="${R_NAMESPACE}" xmlns:x="${BODY_NAMESPACE}" xmlns:mc="${MC_NAMESPACE}" mc:Ignorable="x"><w:body><w:p x:fa="body"><w:r><w:t>b</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:body></w:document>`,
  );
  zip.set(HEADER_PART, sourceHeader(shape));
  const relationships =
    (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "";
  zip.set(
    "word/_rels/document.xml.rels",
    relationships.replace(
      "</Relationships>",
      `<Relationship Id="rIdHeader" Type="${R_NAMESPACE}/header" Target="header1.xml"/></Relationships>`,
    ),
  );
  const types = (await zip.entry("[Content_Types].xml")?.text()) ?? "";
  zip.set(
    "[Content_Types].xml",
    types.replace(
      "</Types>",
      '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
    ),
  );
  return (await zip.generate()).buffer;
};

/**
 * What a save may write: the source, the namespace declared twice more, and
 * 256 characters for each edited paragraph's new properties and ids. A
 * declaration repeated per paragraph exceeds it once the name is wider.
 */
const savedBound = ({ source, width, paragraphs }: SavedBoundOptions): number =>
  source + 2 * width + 256 * paragraphs + 4096;

type SavedBoundOptions = { source: number; width: number; paragraphs: number };

const ROOT_TAG = /<w:hdr\b[^>]*>/u;
const DECLARATION = / xmlns:([^\s=]+)="[^"]*"/gu;
const IGNORABLE = / mc:Ignorable="([^"]*)"/u;

/**
 * The saved root tag with what a save may add taken out: declarations of
 * prefixes the source tag does not declare, and `mc:Ignorable` tokens after
 * the ones the source lists, in its order.
 */
const keptRootTag = (saved: string, source: string): string => {
  const sourceTokens = IGNORABLE.exec(source)?.[1] ?? "";
  return saved
    .replace(DECLARATION, (declaration, prefix: string) =>
      source.includes(` xmlns:${prefix}=`) ? declaration : "",
    )
    .replace(IGNORABLE, (attribute, tokens: string) =>
      tokens === sourceTokens || tokens.startsWith(`${sourceTokens} `)
        ? ` mc:Ignorable="${sourceTokens}"`
        : attribute,
    );
};

const saveEdited = async (shape: Shape) => {
  const parsed = await parseDocx(await packageWith(shape), {
    preloadFonts: false,
  });
  for (const header of parsed.package.headers?.values() ?? [])
    for (const block of header.content)
      if (block.type === "paragraph")
        block.formatting = { ...block.formatting, alignment: "right" };
  const saved = await ZipArchive.read(await repackDocx(parsed));
  const header = (await saved.entry(HEADER_PART)?.text()) ?? "";
  const reread = await parseDocx((await saved.generate()).buffer, {
    preloadFonts: false,
  });
  return { header, reread };
};

const checkSave = async (shape: Shape): Promise<void> => {
  const source = sourceHeader(shape);
  const { header, reread } = await saveEdited(shape);
  expect(header.length).toBeLessThanOrEqual(
    savedBound({ source: source.length, ...shape }),
  );
  const sourceRoot = ROOT_TAG.exec(source)?.[0] ?? "";
  expect(keptRootTag(ROOT_TAG.exec(header)?.[0] ?? "", sourceRoot)).toBe(
    sourceRoot,
  );
  // Every paragraph still carries its attribute in the header's namespace.
  const kept = foreignAttributesOf(reread.package.headers)
    .filter(({ namespace }) => namespace === wideNamespace(shape.width))
    .map(({ value }) => value);
  expect(kept).toEqual(
    Array.from({ length: shape.paragraphs }, (_, index) => `${index}`),
  );
};

describe("foreign namespace declarations on save", () => {
  // Markup that names a body without being one, before the root or inside it.
  test.each([
    { beforeRoot: "", insideRoot: "" },
    { beforeRoot: "<!-- <body> -->", insideRoot: "" },
    { beforeRoot: "<?note <body/>?>", insideRoot: "" },
    { beforeRoot: "", insideRoot: "<!-- <w:body/> -->" },
  ])(
    "a prefix the body binds is kept from every other namespace (%o)",
    async ({ beforeRoot, insideRoot }) => {
      const zip = await ZipArchive.read(await createEmptyDocx());
      zip.set(
        "word/document.xml",
        `${XML_DECLARATION}${beforeRoot}<w:document xmlns:w="${W_NAMESPACE}">${insideRoot}<w:body xmlns:x="${BODY_NAMESPACE}"><w:p xmlns:x="urn:example:inner" x:fa="inner"><w:r><w:t>b</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
      );
      const parsed = await parseDocx((await zip.generate()).buffer, {
        preloadFonts: false,
      });
      const prefixes = parsed.package.foreignNamespaces?.prefixes;
      const inner = [...(prefixes ?? [])].find(
        ([, { uri }]) => uri === "urn:example:inner",
      );
      expect(inner?.[0]).toBeDefined();
      expect(inner?.[0]).not.toBe("x");
    },
  );

  test("any namespace width over many edited paragraphs is declared once", async () => {
    await assertProperty(
      fc.property(
        fc.record({
          width: fc.integer({ min: 1, max: 16 * 1024 }),
          paragraphs: fc.integer({ min: 1, max: 300 }),
        }),
        checkSave,
      ),
      {
        id: "any foreign namespace width over many edited paragraphs is declared once on save",
        numRuns: 12,
        // The widest namespace on the most paragraphs, whatever the draws favour.
        examples: [[{ width: 16 * 1024, paragraphs: 300 }]],
      },
    );
  });
});
