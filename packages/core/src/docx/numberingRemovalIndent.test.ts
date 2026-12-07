// A `w:numId w:val="0"` (ECMA-376 §17.9.18) removes the numbering a paragraph
// would inherit. The leading and first-line indents that position the removed
// marker go with it, from every tier below the removal; the tier that states
// the removal keeps its own `w:ind`, and the trailing indent stays.

import { describe, expect, test } from "bun:test";

import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { layoutDocxHeadless } from "../headless-layout";
import type { ParagraphBlock } from "../layout-engine/types";
import { twipsToPixels } from "../utils/units";
import { parseDocx } from "./parser";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const NUMBERING = `${XML_DECL}<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1080" w:hanging="540"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;

const style = (id: string, basedOn: string | undefined, pPr: string) =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${
    basedOn === undefined ? "" : `<w:basedOn w:val="${basedOn}"/>`
  }<w:pPr>${pPr}</w:pPr></w:style>`;

/** `Numbered` carries the list and positions it; the others build on it. */
const STYLES = `${XML_DECL}<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${[
  style(
    "Numbered",
    "Normal",
    '<w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="1440" w:right="567" w:hanging="720"/>',
  ),
  style("Removed", "Numbered", '<w:numPr><w:numId w:val="0"/></w:numPr>'),
  style(
    "RemovedOwnIndent",
    "Numbered",
    '<w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="360"/>',
  ),
  style("RemovedChild", "Removed", '<w:ind w:left="200"/>'),
  style("Listed", "Normal", '<w:numPr><w:numId w:val="2"/></w:numPr>'),
  style("Renumbered", "Removed", '<w:numPr><w:numId w:val="2"/></w:numPr>'),
].join("")}</w:styles>`;

const paragraph = (styleId: string, pPr = "") =>
  `<w:p><w:pPr><w:pStyle w:val="${styleId}"/>${pPr}</w:pPr><w:r><w:t>${styleId}</w:t></w:r></w:p>`;

const packageOf = (styleId: string, pPr = "") =>
  buildRawPackage({
    styles: STYLES,
    body: `${paragraph(styleId, pPr)}${SECTION()}`,
    parts: [
      {
        path: "word/numbering.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
        relationshipType: "numbering",
        relationshipId: "rIdNumbering",
        body: NUMBERING,
      },
    ],
  });

const indentOf = async (styleId: string, pPr = "") => {
  const result = await layoutDocxHeadless(await packageOf(styleId, pPr));
  if (result.isErr()) throw new Error("layout failed");
  const block = [...result.value.blockLookup.values()]
    .map((entry) => entry.block)
    .find(
      (candidate): candidate is ParagraphBlock =>
        candidate.kind === "paragraph",
    );
  if (block === undefined) throw new Error("no paragraph");
  const indent = block.attrs?.indent;
  return {
    left: indent?.left ?? 0,
    right: indent?.right ?? 0,
    firstLine: indent?.firstLine ?? 0,
    hanging: indent?.hanging ?? 0,
    numbered: block.attrs?.listMarker !== undefined,
  };
};

const px = twipsToPixels;

/** The indents the parser records on the paragraph, in twips. */
const parsedIndentOf = async (styleId: string) => {
  const document = await parseDocx(await packageOf(styleId));
  const [block] = document.package.document.content;
  if (block?.type !== "paragraph") throw new Error("no paragraph");
  const { indentLeft, indentFirstLine, hangingIndent } = block.formatting ?? {};
  return { indentLeft, indentFirstLine, hangingIndent };
};

describe('w:numId w:val="0" removes the indents of the numbering it removes', () => {
  test("a direct removal under a numbered style starts the text at the margin", async () => {
    const indent = await indentOf(
      "Numbered",
      '<w:numPr><w:numId w:val="0"/></w:numPr>',
    );
    expect(indent).toMatchObject({ left: 0, firstLine: 0, hanging: 0 });
    expect(indent.numbered).toBe(false);
  });

  test("a style that removes its base's numbering drops the base's indents", async () => {
    const indent = await indentOf("Removed");
    expect(indent).toMatchObject({ left: 0, firstLine: 0, hanging: 0 });
    expect(indent.numbered).toBe(false);
  });

  test("the removing style keeps its own indent and the base's trailing indent", async () => {
    const indent = await indentOf("RemovedOwnIndent");
    expect(indent.left).toBeCloseTo(px(360), 6);
    expect(indent.right).toBeCloseTo(px(567), 6);
    expect(indent.firstLine).toBe(0);
    expect(indent.hanging).toBe(0);
  });

  test("a style based on the removing style adds its own indent", async () => {
    const indent = await indentOf("RemovedChild");
    expect(indent.left).toBeCloseTo(px(200), 6);
    expect(indent.hanging).toBe(0);
  });

  test("a style that numbers again below the removal takes its new level's indents", async () => {
    const indent = await indentOf("Renumbered");
    expect(indent.numbered).toBe(true);
    expect(indent.left).toBeCloseTo(px(1080), 6);
    expect(indent.hanging).toBeCloseTo(px(540), 6);
  });

  test("the parser gives a style that numbers again below the removal its level's indents", async () => {
    const renumbered = await parsedIndentOf("Renumbered");
    expect(renumbered.indentLeft).toBe(1080);
    expect(renumbered).toEqual(await parsedIndentOf("Listed"));
  });

  test("a paragraph's own w:ind still applies under a removing style", async () => {
    const indent = await indentOf("Removed", '<w:ind w:left="567"/>');
    expect(indent.left).toBeCloseTo(px(567), 6);
  });
});
