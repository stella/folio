/** Packages holding one drawing whose colors a property generates. */

import * as fc from "fast-check";

import { parseDocx } from "../docx/parser";
import {
  findAllDeep,
  getChildElements,
  getLocalName,
  parseXmlDocument,
  type XmlElement,
} from "../docx/xmlParser";
import type { Document } from "../types/document";
import { buildRawPackage, SECTION } from "./documentShapes";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const WP =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
export const NAMESPACES = `xmlns:w="${W}" xmlns:a="${A}" xmlns:mc="${MC}" xmlns:wp="${WP}" xmlns:wps="${WPS}"`;

export const SCHEME = {
  dk1: "111111",
  lt1: "FAFAFA",
  dk2: "223344",
  lt2: "E7E6E6",
  accent1: "4472C4",
  accent2: "ED7D31",
  accent3: "A5A5A5",
  accent4: "FFC000",
  accent5: "5B9BD5",
  accent6: "70AD47",
  hlink: "0563C1",
  folHlink: "954F72",
} as const;

export const HOSTS = ["body", "header"] as const;
export type Host = (typeof HOSTS)[number];

export const fraction = fc.integer({ min: 0, max: 100_000 });
const TRANSFORMS = {
  tint: fraction,
  shade: fraction,
  alpha: fraction,
  lumMod: fc.integer({ min: 0, max: 200_000 }),
  lumOff: fc.integer({ min: -100_000, max: 100_000 }),
} as const;

const transform = fc.oneof(
  ...Object.entries(TRANSFORMS).map(([name, value]) =>
    value.map((val) => `<a:${name} val="${val}"/>`),
  ),
);
const hexDigit = fc.constantFrom(..."0123456789ABCDEFabcdef");
const baseColor = fc.oneof(
  fc
    .constantFrom(...Object.keys(SCHEME), "bg1", "bg2", "tx1", "tx2", "phClr")
    .map((val) => ({ name: "schemeClr", attrs: `val="${val}"` })),
  fc
    .string({ unit: hexDigit, minLength: 6, maxLength: 6 })
    .map((val) => ({ name: "srgbClr", attrs: `val="${val}"` })),
  fc.constantFrom(
    { name: "sysClr", attrs: 'val="windowText" lastClr="000000"' },
    { name: "prstClr", attrs: 'val="cornflowerBlue"' },
    { name: "hslClr", attrs: 'hue="7200000" sat="50000" lum="40000"' },
  ),
);

/** A color element: any base color with up to three transforms, in any order. */
export const colorElement = fc
  .record({
    base: baseColor,
    transforms: fc.array(transform, { maxLength: 3 }),
  })
  .map(({ base: { name, attrs }, transforms }) =>
    transforms.length === 0
      ? `<a:${name} ${attrs}/>`
      : `<a:${name} ${attrs}>${transforms.join("")}</a:${name}>`,
  );

export const FILLS = {
  solid: (color: string) => `<a:solidFill>${color}</a:solidFill>`,
  gradient: (color: string) =>
    `<a:gradFill><a:gsLst><a:gs pos="0">${color}</a:gs>` +
    `<a:gs pos="100000"><a:schemeClr val="bg2"/></a:gs></a:gsLst>` +
    `<a:lin ang="5400000" scaled="0"/></a:gradFill>`,
} as const;

type BoxOptions = {
  fill: string;
  line?: string;
  alternateContent?: boolean;
  /** A shape without text of its own, in place of a text box. */
  textless?: boolean;
};

export const boxXml = ({
  fill,
  line,
  alternateContent = false,
  textless = false,
}: BoxOptions): string => {
  const drawing =
    '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="Box"/>' +
    `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr${textless ? "" : ' txBox="1"'}/>` +
    '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>' +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}` +
    `${line === undefined ? "" : `<a:ln w="12700"><a:solidFill>${line}</a:solidFill></a:ln>`}</wps:spPr>` +
    (textless
      ? ""
      : "<wps:txbx><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx>") +
    "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>";
  return `<w:p><w:r>${
    alternateContent
      ? `<mc:AlternateContent><mc:Choice Requires="wps">${drawing}</mc:Choice></mc:AlternateContent>`
      : drawing
  }</w:r></w:p>`;
};

/** A package with the box in one story, and the document's own mapping. */
export const openBox = async (
  host: Host,
  box: string,
  mapping = "",
  scheme: Record<keyof typeof SCHEME, string> = SCHEME,
): Promise<Document> => {
  const paragraph = "<w:p><w:r><w:t>Outside</w:t></w:r></w:p>";
  const bytes = await buildRawPackage({
    styles: null,
    body:
      (host === "body" ? box : paragraph).replaceAll(
        "<mc:AlternateContent>",
        `<mc:AlternateContent xmlns:mc="${MC}">`,
      ) + SECTION('<w:headerReference w:type="default" r:id="rIdHeader"/>'),
    parts: [
      {
        path: "word/header1.xml",
        contentType: `${WML_CT}.header+xml`,
        relationshipType: "header",
        relationshipId: "rIdHeader",
        body: `<w:hdr ${NAMESPACES}>${host === "header" ? box : paragraph}</w:hdr>`,
      },
      {
        path: "word/settings.xml",
        contentType: `${WML_CT}.settings+xml`,
        relationshipType: "settings",
        relationshipId: "rIdSettings",
        body: `<w:settings xmlns:w="${W}">${mapping}</w:settings>`,
      },
      {
        path: "word/theme/theme1.xml",
        contentType: "application/vnd.openxmlformats-officedocument.theme+xml",
        relationshipType: "theme",
        relationshipId: "rIdTheme",
        body:
          `<a:theme xmlns:a="${A}" name="T"><a:themeElements><a:clrScheme name="T">` +
          Object.entries(scheme)
            .map(
              ([slot, hex]) =>
                `<a:${slot}><a:srgbClr val="${hex}"/></a:${slot}>`,
            )
            .join("") +
          "</a:clrScheme></a:themeElements></a:theme>",
      },
    ],
  });
  return parseDocx(new Uint8Array(bytes).buffer);
};

export type Structure = {
  name: string;
  attrs: Record<string, string>;
  children: Structure[];
};

/** An element without its namespace declarations, which a capture restates. */
export const structure = (element: XmlElement): Structure => ({
  name: element.name ?? "",
  attrs: Object.fromEntries(
    Object.entries(element.attributes ?? {})
      .filter(([name]) => !name.startsWith("xmlns"))
      .map(([name, value]) => [name, String(value)]),
  ),
  children: getChildElements(element).map(structure),
});

/** Every color element the box's shape properties state, in document order. */
export const colorElements = (xml: string): Structure[] => {
  const root = parseXmlDocument(xml);
  const colors: Structure[] = [];
  const visit = (element: XmlElement): void => {
    if (getLocalName(element.name ?? "").endsWith("Clr")) {
      colors.push(structure(element));
      return;
    }
    getChildElements(element).forEach(visit);
  };
  findAllDeep(root, "wps", "spPr").forEach(visit);
  return colors;
};
