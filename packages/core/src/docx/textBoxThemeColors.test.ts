import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document, Theme } from "../types/document";
import { parseBlockContent } from "./blockContentParser";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import { parseSettings } from "./settingsParser";
import type { XmlElement } from "./xmlParser";
import { parseXmlDocument } from "./xmlParser";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const WP =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

const THEME: Theme = {
  colorScheme: {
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
  },
};

function makeTextBoxDocument(
  schemeVal: string,
  settingsXml: string | null = null,
): Document {
  const xml =
    `<w:body xmlns:w="${W}" xmlns:a="${A}" xmlns:wp="${WP}" xmlns:wps="${WPS}">` +
    `<w:p><w:r><w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="Box"/>` +
    `<a:graphic><a:graphicData uri="${WPS}">` +
    `<wps:wsp><wps:cNvSpPr txBox="1"/>` +
    `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:schemeClr val="${schemeVal}"/></a:solidFill>` +
    `<a:ln w="12700"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln>` +
    `</wps:spPr>` +
    `<wps:txbx><w:txbxContent><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
    `<wps:bodyPr/></wps:wsp>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>`;
  const root = parseXmlDocument(xml) as XmlElement | null;
  if (!root) {
    throw new Error("Failed to parse test body XML");
  }
  const content = parseBlockContent(root, null, null, null, null, null);
  return {
    package: {
      document: { content },
      theme: THEME,
      settings: parseSettings(settingsXml),
    },
  };
}

describe("text box DrawingML scheme colors", () => {
  test("resolves bg2 fill and tx1 outline through default clrSchemeMapping and saves original tokens", () => {
    const doc = makeTextBoxDocument("bg2");
    const pm = toProseDoc(doc);
    const box = pm.firstChild;
    expect(box?.type.name).toBe("textBox");
    expect(box?.attrs["fillColor"]).toBe("#E7E6E6");
    expect(box?.attrs["outlineColor"]).toBe("#111111");

    const savedDoc = fromProseDoc(pm, doc, {
      stylesheetSource: { type: "package" },
    });
    const firstBlock = savedDoc.package.document.content[0];
    expect(firstBlock?.type).toBe("paragraph");
    if (firstBlock?.type === "paragraph") {
      const xml = serializeParagraph(firstBlock);
      expect(xml).toContain('<a:schemeClr val="bg2"/>');
      expect(xml).toContain('<a:schemeClr val="tx1"/>');
    }
  });

  test("resolves bg1, bg2, tx1, tx2 through settings.xml w:clrSchemeMapping and preserves tokens on save", () => {
    const schemeTargets = [
      { attr: "light1", slot: "lt1" as const },
      { attr: "dark1", slot: "dk1" as const },
      { attr: "light2", slot: "lt2" as const },
      { attr: "dark2", slot: "dk2" as const },
      { attr: "accent1", slot: "accent1" as const },
      { attr: "accent2", slot: "accent2" as const },
    ] as const;
    const mappedTokens = [
      { scheme: "bg1", mapAttr: "bg1" },
      { scheme: "bg2", mapAttr: "bg2" },
      { scheme: "tx1", mapAttr: "t1" },
      { scheme: "tx2", mapAttr: "t2" },
    ] as const;

    fc.assert(
      fc.property(
        fc.constantFrom(...mappedTokens),
        fc.constantFrom(...schemeTargets),
        (token, target) => {
          const settingsXml =
            `<w:settings xmlns:w="${W}">` +
            `<w:clrSchemeMapping w:${token.mapAttr}="${target.attr}"/>` +
            `</w:settings>`;
          const doc = makeTextBoxDocument(token.scheme, settingsXml);
          const pm = toProseDoc(doc);
          const box = pm.firstChild;
          expect(box?.type.name).toBe("textBox");
          expect(box?.attrs["fillColor"]).toBe(
            `#${THEME.colorScheme![target.slot]}`,
          );

          const savedDoc = fromProseDoc(pm, doc, {
            stylesheetSource: { type: "package" },
          });
          const firstBlock = savedDoc.package.document.content[0];
          expect(firstBlock?.type).toBe("paragraph");
          if (firstBlock?.type === "paragraph") {
            const xml = serializeParagraph(firstBlock);
            expect(xml).toContain(`<a:schemeClr val="${token.scheme}"/>`);
          }
        },
      ),
      { numRuns: 30 },
    );
  });
});
