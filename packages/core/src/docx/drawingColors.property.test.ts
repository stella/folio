/**
 * A drawing's color element (`EG_ColorChoice`, ECMA-376 §20.1.2.3) is content
 * folio does not own: editing the text beside it, in the body or in a header,
 * leaves the element as authored, and what a box paints follows the document's
 * theme and `w:clrSchemeMapping`.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import type { Node as PMNode } from "prosemirror-model";
import { Transform } from "prosemirror-transform";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { convertNoteStoryToFlowBlocks } from "../layout-bridge/convert/footnoteLayout";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import type { FlowBlock } from "../layout-engine/types";
import { resolveDocumentLayoutSettings } from "../paged-layout/documentLayoutSettings";
import {
  fromProseDoc,
  proseDocToBlocks,
} from "../prosemirror/conversion/fromProseDoc";
import {
  headerFooterToProseDoc,
  toProseDoc,
} from "../prosemirror/conversion/toProseDoc";
import type { Document, DrawingColorValue } from "../types/document";
import { resolveDrawingColor } from "../utils/colorResolver";
import { parseDocx } from "./parser";
import { repackDocx } from "./rezip";
import { serializeRun } from "./serializer/runSerializer";
import {
  findAllDeep,
  getChildElements,
  getLocalName,
  parseXmlDocument,
  type XmlElement,
} from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(30_000));

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const WP =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const NAMESPACES = `xmlns:w="${W}" xmlns:a="${A}" xmlns:mc="${MC}" xmlns:wp="${WP}" xmlns:wps="${WPS}"`;

const SCHEME = {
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

const HOSTS = ["body", "header"] as const;
type Host = (typeof HOSTS)[number];

const fraction = fc.integer({ min: 0, max: 100_000 });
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
const colorElement = fc
  .record({
    base: baseColor,
    transforms: fc.array(transform, { maxLength: 3 }),
  })
  .map(({ base: { name, attrs }, transforms }) =>
    transforms.length === 0
      ? `<a:${name} ${attrs}/>`
      : `<a:${name} ${attrs}>${transforms.join("")}</a:${name}>`,
  );

const FILLS = {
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
};

const boxXml = ({
  fill,
  line,
  alternateContent = false,
}: BoxOptions): string => {
  const drawing =
    '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="Box"/>' +
    `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/>` +
    '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>' +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}` +
    `${line === undefined ? "" : `<a:ln w="12700"><a:solidFill>${line}</a:solidFill></a:ln>`}</wps:spPr>` +
    "<wps:txbx><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx>" +
    "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>";
  return `<w:p><w:r>${
    alternateContent
      ? `<mc:AlternateContent><mc:Choice Requires="wps">${drawing}</mc:Choice></mc:AlternateContent>`
      : drawing
  }</w:r></w:p>`;
};

/** A package with the box in one story, and the document's own mapping. */
const openBox = async (
  host: Host,
  box: string,
  mapping = "",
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
          Object.entries(SCHEME)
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

/** Type a character into the box, the edit that stops its markup replaying. */
const typeInBox = (doc: PMNode): PMNode => {
  let at: number | undefined;
  doc.descendants((node, pos, parent) => {
    if (node.isText && node.text === "Boxed" && parent !== null) {
      at = pos + 1;
    }
  });
  if (at === undefined) {
    throw new Error("the box did not open as editable text");
  }
  return new Transform(doc).insert(at, doc.type.schema.text("x")).doc;
};

const headerOf = (document: Document) => {
  const [header] = document.package.headers?.values() ?? [];
  if (header === undefined) {
    throw new Error("the package opened without its header");
  }
  return header;
};

const editAndSave = async (host: Host, document: Document): Promise<string> => {
  let edited = document;
  if (host === "body") {
    edited = fromProseDoc(typeInBox(toProseDoc(document)), document, {
      stylesheetSource: { type: "package" },
    });
  } else {
    const header = headerOf(document);
    header.content = proseDocToBlocks(
      typeInBox(headerFooterToProseDoc(header.content)),
      header.content,
    );
  }
  const zip = await ZipArchive.read(await repackDocx(edited));
  const part = host === "body" ? "word/document.xml" : "word/header1.xml";
  return (await zip.entry(part)?.text()) ?? "";
};

type Structure = {
  name: string;
  attrs: Record<string, string>;
  children: Structure[];
};

/** An element without its namespace declarations, which a capture restates. */
const structure = (element: XmlElement): Structure => ({
  name: element.name ?? "",
  attrs: Object.fromEntries(
    Object.entries(element.attributes ?? {})
      .filter(([name]) => !name.startsWith("xmlns"))
      .map(([name, value]) => [name, String(value)]),
  ),
  children: getChildElements(element).map(structure),
});

/** Every color element the box's shape properties state, in document order. */
const colorElements = (xml: string): Structure[] => {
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

const fillColorOf = (blocks: readonly FlowBlock[]): string | undefined => {
  const box = blocks.find((block) => block.kind === "textBox");
  if (box === undefined) {
    throw new Error("the box did not reach the layout");
  }
  return box.fillColor;
};

/** What the box paints on the page, through the options the layout uses. */
const paintedFill = (host: Host | "note", document: Document) => {
  const { bodyFlowOptions, storyFlowOptions } = resolveDocumentLayoutSettings(
    document.package.settings,
  );
  const theme = document.package.theme ?? null;
  // A header and a note share one conversion of their story's options.
  return fillColorOf(
    host === "body"
      ? toFlowBlocks(toProseDoc(document), { ...bodyFlowOptions, theme })
      : convertNoteStoryToFlowBlocks(headerOf(document).content, {
          ...storyFlowOptions,
          theme,
          measureBlocks: () => [],
        }).flowBlocks,
  );
};

describe("drawing colors", () => {
  test("an edit inside a box leaves its color elements as authored", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.record({
          host: fc.constantFrom(...HOSTS),
          fill: fc.constantFrom("solid", "gradient"),
          fillColor: colorElement,
          line: colorElement,
          alternateContent: fc.boolean(),
        }),
        async ({ host, fill, fillColor, line, alternateContent }) => {
          const box = boxXml({
            fill: FILLS[fill](fillColor),
            line,
            alternateContent,
          });
          const saved = await editAndSave(host, await openBox(host, box));

          expect(saved).toContain("Bxoxed");
          expect(colorElements(saved)).toEqual(
            colorElements(`<w:hdr ${NAMESPACES}>${box}</w:hdr>`),
          );
        },
      ),
      { numRuns: 60, id: "docx.drawingColors.survive-box-edit" },
    );
  });

  test("mapped scheme colors paint the slot the document maps them to", async () => {
    const mapped = [
      { token: "bg1", key: "bg1", unmapped: "lt1" },
      { token: "tx1", key: "t1", unmapped: "dk1" },
      { token: "bg2", key: "bg2", unmapped: "lt2" },
      { token: "tx2", key: "t2", unmapped: "dk2" },
    ] as const;
    const slots = [
      { index: undefined, slot: undefined },
      { index: "light1", slot: "lt1" },
      { index: "dark1", slot: "dk1" },
      { index: "light2", slot: "lt2" },
      { index: "dark2", slot: "dk2" },
      { index: "accent2", slot: "accent2" },
    ] as const;
    await assertProperty(
      fc.asyncProperty(
        fc.constantFrom("body", "note"),
        fc.constantFrom(...mapped),
        fc.constantFrom(...slots),
        async (host, { token, key, unmapped }, { index, slot }) => {
          const document = await openBox(
            host === "body" ? "body" : "header",
            boxXml({ fill: FILLS.solid(`<a:schemeClr val="${token}"/>`) }),
            index === undefined
              ? ""
              : `<w:clrSchemeMapping w:${key}="${index}"/>`,
          );
          expect(paintedFill(host, document)).toBe(
            `#${SCHEME[slot ?? unmapped]}`,
          );
        },
      ),
      { numRuns: 40, id: "docx.drawingColors.document-mapping" },
    );
  });

  test("a color built without markup writes values the schema allows", () => {
    const hexByte = fc
      .integer({ min: 0, max: 255 })
      .map((byte) => byte.toString(16).padStart(2, "0"));
    assertProperty(
      fc.property(hexByte, hexByte, fraction, (tint, shade, alpha) => {
        const color: DrawingColorValue = {
          themeColor: "accent1",
          themeTint: tint,
          themeShade: shade,
          alpha,
        };
        const xml = serializeRun({
          type: "run",
          content: [
            {
              type: "shape",
              shape: {
                type: "shape",
                shapeType: "rect",
                size: { width: 9525, height: 9525 },
                fill: { type: "solid", color },
              },
            },
          ],
        });
        const [element] = colorElements(`<w:hdr ${NAMESPACES}>${xml}</w:hdr>`);
        const value = (hex: string) =>
          String(Math.round((Number.parseInt(hex, 16) / 255) * 100_000));
        expect(element).toEqual({
          name: "a:schemeClr",
          attrs: { val: "accent1" },
          children: [
            { name: "a:tint", attrs: { val: value(tint) }, children: [] },
            { name: "a:shade", attrs: { val: value(shade) }, children: [] },
            { name: "a:alpha", attrs: { val: String(alpha) }, children: [] },
          ],
        });
      }),
      { numRuns: 100, id: "docx.drawingColors.serialized-transforms" },
    );
  });

  test("a new fill leaves nothing of the authored one", async () => {
    const document = await openBox(
      "body",
      boxXml({
        fill: FILLS.solid(
          '<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>',
        ),
      }),
    );
    const doc = toProseDoc(document);
    const edited = new Transform(doc).setNodeAttribute(0, "fill", {
      type: "solid",
      color: { rgb: "00FF00" },
    }).doc;
    const [paragraph] = fromProseDoc(edited, document, {
      stylesheetSource: { type: "package" },
    }).package.document.content;
    expect(JSON.stringify(paragraph)).not.toContain("accent1");
    expect(JSON.stringify(paragraph)).toContain('"rgb":"00FF00"');
  });

  test("luminance and alpha transforms paint", () => {
    const theme = { colorScheme: SCHEME };
    const painted = (transforms: Partial<DrawingColorValue>) =>
      resolveDrawingColor({ themeColor: "accent1", ...transforms }, theme);
    // "Lighter 80%" and "Darker 25%" of the default first accent.
    expect(
      painted({ luminanceModulation: 20_000, luminanceOffset: 80_000 }),
    ).toBe("#DAE3F3");
    expect(painted({ luminanceModulation: 75_000 })).toBe("#2F5597");
    expect(painted({ alpha: 0 })).toBe("#4472C400");
    expect(painted({ alpha: 100_000 })).toBe("#4472C4");
  });
});
