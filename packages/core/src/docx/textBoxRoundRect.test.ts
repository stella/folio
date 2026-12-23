import { afterEach, beforeEach, describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { measureTextBoxBlock } from "../layout-engine/measure/measureBlocks";
import { resetCanvasContext } from "../layout-engine/measure/measureContainer";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import { resolveTextBoxPresetGeometry } from "../layout-engine/measure/textBoxGeometry";
import type { TextBoxBlock } from "../layout-engine/types";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document } from "../types/document";
import { parseBlockContent } from "./blockContentParser";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import type { XmlElement } from "./xmlParser";
import { parseXmlDocument } from "./xmlParser";

const originalDocument = globalThis.document;

beforeEach(() => {
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: {
      createElement(tagName: string) {
        if (tagName !== "canvas") {
          return {};
        }
        return {
          getContext() {
            return {
              font: "",
              measureText(text: string) {
                return { width: text.length * 7 };
              },
            };
          },
        };
      },
    },
  });
  resetCanvasContext();
});

afterEach(() => {
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: originalDocument,
  });
  resetCanvasContext();
});

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const WP =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

function parseTextBoxDoc(prst: string, avLstXml = "<a:avLst/>"): Document {
  const xml =
    `<w:body xmlns:w="${W}" xmlns:a="${A}" xmlns:wp="${WP}" xmlns:wps="${WPS}">` +
    `<w:p><w:r><w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="RoundBox"/>` +
    `<a:graphic><a:graphicData uri="${WPS}">` +
    `<wps:wsp><wps:cNvSpPr txBox="1"/>` +
    `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>` +
    `<a:prstGeom prst="${prst}">${avLstXml}</a:prstGeom>` +
    `</wps:spPr>` +
    `<wps:txbx><w:txbxContent><w:p><w:r><w:t>Rounded box text that wraps when inset reduces inner width</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
    `<wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720"/>` +
    `</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>`;
  const root = parseXmlDocument(xml) as XmlElement | null;
  if (!root) throw new Error("Failed to parse test body XML");
  return {
    package: {
      document: {
        content: parseBlockContent(root, null, null, null, null, null),
      },
    },
  };
}

describe("roundRect text box preset geometry and text inset", () => {
  test("parses roundRect geometry, applies inner text-rect inset in measurement, and preserves prstGeom on save", () => {
    const rectDoc = parseTextBoxDoc("rect");
    const roundDoc = parseTextBoxDoc("roundRect");

    const rectPm = toProseDoc(rectDoc);
    const roundPm = toProseDoc(roundDoc);
    expect(roundPm.firstChild?.attrs["shapeType"]).toBe("roundRect");

    const rectBlock = toFlowBlocks(rectPm).find(
      (b): b is TextBoxBlock => b.kind === "textBox",
    )!;
    const roundBlock = toFlowBlocks(roundPm).find(
      (b): b is TextBoxBlock => b.kind === "textBox",
    )!;
    expect(roundBlock.shapeType).toBe("roundRect");

    const rectMeasure = measureTextBoxBlock(rectBlock, NO_FIELD_VALUES);
    const roundMeasure = measureTextBoxBlock(roundBlock, NO_FIELD_VALUES);
    const rectFirstLine =
      rectMeasure.innerMeasures[0]?.kind === "paragraph"
        ? (rectMeasure.innerMeasures[0].lines[0]?.width ?? 0)
        : 0;
    const roundFirstLine =
      roundMeasure.innerMeasures[0]?.kind === "paragraph"
        ? (roundMeasure.innerMeasures[0].lines[0]?.width ?? 0)
        : 0;
    expect(roundFirstLine).toBeLessThanOrEqual(rectFirstLine);

    const saved = fromProseDoc(roundPm, roundDoc, {
      stylesheetSource: { type: "package" },
    });
    const p = saved.package.document.content[0];
    expect(p?.type).toBe("paragraph");
    if (p?.type === "paragraph") {
      expect(serializeParagraph(p)).toContain('<a:prstGeom prst="roundRect">');
    }
  });

  test(
    "roundRect radius and text-rect inset satisfy geometric bounds for any box size and adjustment",
    () => {
      fc.assert(
        fc.property(
          fc.double({ min: 1, max: 2000, noNaN: true }),
          fc.double({ min: 1, max: 2000, noNaN: true }),
          fc.integer({ min: -50_000, max: 100_000 }),
          (width, height, adj) => {
            const geom = resolveTextBoxPresetGeometry({
              width,
              height,
              shapeType: "roundRect",
              geometryAdjustments: [{ name: "adj", formula: `val ${adj}` }],
            });
            const shortSide = Math.min(width, height);
            expect(geom.borderRadius).toBeGreaterThanOrEqual(0);
            expect(geom.borderRadius).toBeLessThanOrEqual(shortSide / 2 + 1e-9);
            expect(geom.textRectInset.left).toBeGreaterThanOrEqual(0);
            expect(geom.textRectInset.left).toBeLessThanOrEqual(
              geom.borderRadius + 1e-9,
            );
            expect(geom.textRectInset.left).toBe(geom.textRectInset.right);
            expect(geom.textRectInset.top).toBe(geom.textRectInset.bottom);
            expect(
              width - geom.textRectInset.left - geom.textRectInset.right,
            ).toBeGreaterThan(0);
          },
        ),
        propertyConfig(),
      );
    },
    propertyTestTimeout(15_000),
  );
});
