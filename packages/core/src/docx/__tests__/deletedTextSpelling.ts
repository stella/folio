import { panic } from "better-result";

import { ZipArchive } from "@stll/docx-core/zip";

import { createEmptyDocx } from "../rezip";
import {
  getLocalName,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "../xmlParser";

const LIVE_TEXT: ReadonlySet<string> = new Set(["t", "instrText"]);
const DELETED_TEXT: ReadonlySet<string> = new Set(["delText", "delInstrText"]);

/**
 * The path of every text element a part spells against its place: live text
 * under a `w:del`, or deleted text under none. A paragraph starts over, as the
 * paragraphs of a text box have revisions of their own.
 */
export const misspelledText = (xml: string): string[] => {
  const found: string[] = [];
  const walk = (node: XmlElement, path: readonly string[]): void => {
    if (node.type !== "element") return;
    const local = getLocalName(node.name);
    const name = WORDPROCESSINGML_NAMESPACE_URIS.has(node.namespaceUri ?? "")
      ? local
      : `?${local}`;
    const here = name === "p" ? ["p"] : [...path, name];
    const deleted = path.includes("del");
    if (deleted ? LIVE_TEXT.has(name) : DELETED_TEXT.has(name))
      found.push(here.join(">"));
    for (const child of node.elements ?? []) walk(child, here);
  };
  for (const root of parseXml(xml, OOXML_NAMESPACE_SCOPE).elements ?? [])
    walk(root, []);
  return found;
};

export const NAMESPACES =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:v="urn:schemas-microsoft-com:vml" mc:Ignorable="w14"';
export const TARGET = "10000001";

export const run = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const control = (inner: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
export const link = (inner: string) =>
  `<w:hyperlink w:anchor="place">${inner}</w:hyperlink>`;
export const field = (inner: string) =>
  `<w:fldSimple w:instr=" QUOTE x ">${inner}</w:fldSimple>`;
export const tag = (inner: string) =>
  `<w:smartTag w:uri="urn:example" w:element="term">${inner}</w:smartTag>`;
export const customXml = (inner: string) =>
  `<w:customXml w:uri="urn:example" w:element="term">${inner}</w:customXml>`;
export const fieldCharacter = (type: string) =>
  `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
export const wholeField = (inner: string) =>
  `${fieldCharacter("begin")}<w:r><w:instrText xml:space="preserve"> QUOTE x </w:instrText></w:r>${fieldCharacter("separate")}${inner}${fieldCharacter("end")}`;
export const textBox = (inner: string) =>
  `<w:r><w:pict><v:rect style="width:50pt;height:50pt"><v:textbox><w:txbxContent><w:p>${inner}</w:p></w:txbxContent></v:textbox></v:rect></w:pict></w:r>`;
export const revision = (
  kind: "del" | "ins" | "moveFrom",
  inner: string,
  author = "Author",
) =>
  `<w:${kind} w:id="901" w:author="${author}" w:date="2026-01-01T00:00:00Z">${inner}</w:${kind}>`;

/** Run text respelled as a deletion spells it. */
export const deleted = (xml: string) =>
  xml
    .replaceAll(/<(\/?)w:t(?=[ >])/gu, "<$1w:delText")
    .replaceAll(/<(\/?)w:instrText(?=[ >])/gu, "<$1w:delInstrText");

/** A package whose target paragraph, if any, holds the markup. */
export const packageOf = async (
  target: string | null,
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<w:document ${NAMESPACES}><w:body>` +
      `<w:p w14:paraId="10000003"><w:bookmarkStart w:id="9" w:name="place"/>${run("Start")}<w:bookmarkEnd w:id="9"/></w:p>` +
      (target === null
        ? ""
        : `<w:p w14:paraId="${TARGET}">${run("Before ")}${target}${run(" after")}</w:p>`) +
      `<w:p w14:paraId="10000002">${run("Next")}</w:p></w:body></w:document>`,
  );
  return (await zip.generate()).slice().buffer;
};

export const documentXml = async (bytes: ArrayBuffer): Promise<string> =>
  (await (await ZipArchive.read(bytes)).entry("word/document.xml")?.text()) ??
  panic("The package has a document part.");
