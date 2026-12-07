// `w:doNotUseHTMLParagraphAutoSpacing` reaches every story's paragraphs from
// settings.xml: with it on, `w:beforeAutospacing`/`w:afterAutospacing` give
// no automatic spacing and the stated measurement stays.

import { describe, expect, test } from "bun:test";

import { buildRawPackage, SECTION } from "../../__tests__/documentShapes";
import { layoutDocxHeadless } from "../../headless-layout";
import type { ParagraphBlock } from "../../layout-engine/types";
import { AUTO_PARAGRAPH_SPACING_PX, twipsToPixels } from "../../utils/units";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const STYLES = `${XML_DECL}<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;

const spacingOf = async (compat: string) => {
  const bytes = await buildRawPackage({
    styles: STYLES,
    body:
      '<w:p><w:pPr><w:spacing w:before="100" w:beforeAutospacing="1" w:after="300" w:afterAutospacing="1"/></w:pPr>' +
      `<w:r><w:t>Auto spaced</w:t></w:r></w:p>${SECTION()}`,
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
  const result = await layoutDocxHeadless(bytes);
  if (result.isErr()) throw new Error("layout failed");
  const block = [...result.value.blockLookup.values()]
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
