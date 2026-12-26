/**
 * A drawing's color element (`EG_ColorChoice`, ECMA-376 §20.1.2.3) is content
 * folio does not own: editing the text beside it, in the body or in a header,
 * leaves the element as authored, and what a box paints follows the document's
 * theme and `w:clrSchemeMapping`.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import type { Node as PMNode } from "prosemirror-model";
import { Transform } from "prosemirror-transform";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  boxXml,
  colorElement,
  colorElements,
  FILLS,
  fraction,
  type Host,
  HOSTS,
  NAMESPACES,
  openBox,
  SCHEME,
} from "../__tests__/drawingColorPackages";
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
import { repackDocx } from "./rezip";
import { serializeRun } from "./serializer/runSerializer";

setDefaultTimeout(propertyTestTimeout(30_000));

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
      fc.property(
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
      fc.property(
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

  test("a color built without markup writes values the schema allows", async () => {
    const hexByte = fc
      .integer({ min: 0, max: 255 })
      .map((byte) => byte.toString(16).padStart(2, "0"));
    await assertProperty(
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

  test("a line keeps its dash without a width", async () => {
    const line = '<a:schemeClr val="accent1"/>';
    const saved = await editAndSave(
      "body",
      await openBox(
        "body",
        boxXml({ fill: "<a:noFill/>", line }).replace(
          /<a:ln w="12700">(.*?)<\/a:ln>/u,
          '<a:ln>$1<a:prstDash val="sysDash"/></a:ln>',
        ),
      ),
    );
    expect(saved).toContain(
      `<a:ln><a:solidFill>${line}</a:solidFill><a:prstDash val="sysDash"/></a:ln>`,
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
    // An alpha that rounds to opaque is the opaque color.
    expect(painted({ alpha: 99_804 })).toBe("#4472C4");
  });
});
