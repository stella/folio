// `w:doNotUseHTMLParagraphAutoSpacing` reaches every story's paragraphs from
// settings.xml: with it on, `w:beforeAutospacing`/`w:afterAutospacing` give
// no automatic spacing and the stated measurement stays.

import { describe, expect, test } from "bun:test";

import { buildRawPackage, SECTION } from "../../__tests__/documentShapes";
import { installHeadlessMeasureProvider } from "../../fonts/headlessMeasure";
import { layoutDocxHeadless } from "../../headless-layout";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../../layout-engine/measure/measureProvider";
import type { ParagraphBlock } from "../../layout-engine/types";
import { AUTO_PARAGRAPH_SPACING_PX, twipsToPixels } from "../../utils/units";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const STYLES = `${XML_DECL}<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;

const layout = async (compat: string, body: string) => {
  const bytes = await buildRawPackage({
    styles: STYLES,
    body,
    parts: [
      {
        path: "word/settings.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
        relationshipType: "settings",
        relationshipId: "rIdSettings",
        body: `${XML_DECL}<w:settings xmlns:w="${W_NS}"><w:compat>${compat}</w:compat></w:settings>`,
      },
    ],
  });
  const previous = getMeasureProvider();
  try {
    installHeadlessMeasureProvider({ load: () => [] });
    return (await layoutDocxHeadless(bytes)).unwrap();
  } finally {
    setMeasureProvider(previous);
  }
};

const spacingOf = async (compat: string) => {
  const result = await layout(
    compat,
    '<w:p><w:pPr><w:spacing w:before="100" w:beforeAutospacing="1" w:after="300" w:afterAutospacing="1"/></w:pPr>' +
      `<w:r><w:t>Auto spaced</w:t></w:r></w:p>${SECTION()}`,
  );
  const block = [...result.blockLookup.values()]
    .map((entry) => entry.block)
    .find(
      (candidate): candidate is ParagraphBlock =>
        candidate.kind === "paragraph",
    );
  return block?.attrs;
};

describe("w:doNotUseHTMLParagraphAutoSpacing", () => {
  test("automatic spacing replaces the stated measurement by default", async () => {
    const attrs = await spacingOf("");
    expect(attrs?.spacing?.before).toBe(AUTO_PARAGRAPH_SPACING_PX);
    expect(attrs?.spacing?.after).toBe(AUTO_PARAGRAPH_SPACING_PX);
  });

  test("with the setting on, each side keeps its stated measurement", async () => {
    const attrs = await spacingOf("<w:doNotUseHTMLParagraphAutoSpacing/>");
    expect(attrs?.spacing?.before).toBeCloseTo(twipsToPixels(100), 6);
    expect(attrs?.spacing?.after).toBeCloseTo(twipsToPixels(300), 6);
    expect(attrs?.automaticSpacing).toBeUndefined();
  });
});

const additive = "<w:doNotUseHTMLParagraphAutoSpacing/>";
const pair = (first = "", second = "") =>
  `<w:p><w:pPr>${first}<w:spacing w:before="0" w:after="180" w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>Opening</w:t></w:r></w:p>` +
  `<w:p><w:pPr>${second}<w:spacing w:before="120" w:after="0" w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>Closing</w:t></w:r></w:p>`;

const contextual = "<w:contextualSpacing/>";
test.each([
  { compat: "", first: "", second: "", gap: 12 },
  { compat: additive, first: "", second: "", gap: 20 },
  { compat: additive, first: contextual, second: "", gap: 8 },
  { compat: additive, first: "", second: contextual, gap: 12 },
  { compat: additive, first: contextual, second: contextual, gap: 0 },
])(
  "combines each surviving side after contextual suppression %j",
  async ({ compat, first, second, gap }) => {
    const content = pair(first, second);
    const table =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>' +
      content +
      "</w:tc></w:tr></w:tbl>";
    const result = await layout(compat, content + table + "<w:p/>" + SECTION());
    const [a, b, cell] = result.layout.pages.at(0)?.fragments ?? [];
    if (!a || !b || cell?.kind !== "table")
      throw new TypeError("Expected two paragraphs and one table");
    expect(b.y - a.y - a.height).toBeCloseTo(gap, 5);
    expect(cell.height).toBeCloseTo(a.height + b.height + gap, 5);
  },
);

test("a gap that exceeds the remaining height moves the second paragraph to a fresh page", async () => {
  const body =
    pair() +
    '<w:sectPr><w:pgSz w:w="12240" w:h="3720"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';
  const standard = await layout("", body);
  const added = await layout(additive, body);
  expect(standard.layout.pages).toHaveLength(1);
  expect(added.layout.pages).toHaveLength(2);
  expect(added.layout.pages.at(1)?.fragments.at(0)?.y).toBe(96);
});
