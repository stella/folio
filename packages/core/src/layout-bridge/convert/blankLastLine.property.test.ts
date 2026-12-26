/**
 * The paragraph mark sizes the last line of a paragraph when that line holds
 * only tabs and breaking spaces, as it sizes an empty paragraph. Read from a
 * package, where the mark, the runs and the style each state a font.
 */
import { beforeEach, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { parseDocx } from "../../docx/parser";
import { RELATIONSHIP_TYPES } from "../../docx/relsParser";
import { installFixedWidthProvider } from "../../layout-engine/measure/__tests__/fixedWidthProvider";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../../layout-engine/measure/measureParagraph";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../../layout-engine/measure/measureProvider";
import type { ParagraphBlock } from "../../layout-engine/types";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import { toFlowBlocks } from "./toFlowBlocks";

setDefaultTimeout(propertyTestTimeout(120_000));

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const FACES = ["Arial", "Arial Narrow", "Times New Roman"] as const;

/** A single-line ratio of its own for each face, so a wrong face shows. */
const RATIO: Record<string, number> = {
  Arial: 1.15,
  "Arial Narrow": 1.05,
  "Times New Roman": 1.3,
};

beforeEach(() => {
  installFixedWidthProvider();
  const fixed = getMeasureProvider();
  setMeasureProvider({
    ...fixed,
    getFontMetrics: (style) => ({
      ...fixed.getFontMetrics(style),
      singleLineRatio: RATIO[style.fontFamily ?? ""] ?? 1.15,
    }),
  });
});

type Font = { size?: number | undefined; face?: string | undefined };

const rPr = ({ size, face }: Font): string =>
  `<w:rPr>${face === undefined ? "" : `<w:rFonts w:ascii="${face}" w:hAnsi="${face}"/>`}` +
  `${size === undefined ? "" : `<w:sz w:val="${size}"/>`}</w:rPr>`;

const packageOf = async (
  style: Font,
  character: Font,
  paragraphs: string,
): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
      `</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId2" Type="${RELATIONSHIP_TYPES.styles}" Target="styles.xml"/></Relationships>`,
  );
  zip.set(
    "word/styles.xml",
    `${HEAD}<w:styles xmlns:w="${W}">` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${rPr(style)}</w:style>` +
      `<w:style w:type="character" w:styleId="Mark"><w:name w:val="Mark"/>${rPr(character)}</w:style>` +
      `</w:styles>`,
  );
  zip.set(
    "word/document.xml",
    `${HEAD}<w:document xmlns:w="${W}"><w:body>${paragraphs}` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  );
  return new Uint8Array(await zip.generate({ compression: "store" })).buffer;
};

const halfPoints = fc.integer({ min: 12, max: 80 });
const statedFont: fc.Arbitrary<Font> = fc.record({
  size: fc.option(halfPoints, { nil: undefined }),
  face: fc.option(fc.constantFrom(...FACES), { nil: undefined }),
});
const blanks = fc.array(
  fc.record({
    font: statedFont,
    content: fc.constantFrom("<w:tab/>", '<w:t xml:space="preserve">  </w:t>'),
  }),
  { maxLength: 4 },
);

const lastLineOf = (block: ParagraphBlock) => {
  const { lines } = measureParagraph(block, 100_000, {
    fieldValues: NO_FIELD_VALUES,
  });
  const line = lines.at(-1);
  if (line === undefined) throw new TypeError("Missing the last line");
  return line;
};

test("a blank last line is as high as an empty paragraph with its mark", async () => {
  await assertProperty(
    fc.property(
      fc.record({
        style: statedFont,
        character: statedFont,
        mark: statedFont,
        namesStyle: fc.boolean(),
        blanks,
        lineBefore: fc.option(statedFont, { nil: undefined }),
      }),
      async ({ style, character, mark, namesStyle, lineBefore, ...line }) => {
        const pPr = `<w:pPr>${rPr(mark).replace(
          "<w:rPr>",
          namesStyle ? '<w:rPr><w:rStyle w:val="Mark"/>' : "<w:rPr>",
        )}</w:pPr>`;
        const before =
          lineBefore === undefined
            ? ""
            : `<w:r>${rPr(lineBefore)}<w:t>Name:</w:t><w:br/></w:r>`;
        const content = line.blanks
          .map((blank) => `<w:r>${rPr(blank.font)}${blank.content}</w:r>`)
          .join("");
        const document = await parseDocx(
          await packageOf(
            style,
            character,
            `<w:p>${pPr}</w:p><w:p>${pPr}${before}${content}</w:p>`,
          ),
        );
        const styles = document.package.styles;
        const styleOptions = styles === undefined ? {} : { styles };
        const [empty, blank] = toFlowBlocks(
          toProseDoc(document, styleOptions),
          styleOptions,
        );
        if (empty?.kind !== "paragraph" || blank?.kind !== "paragraph") {
          throw new TypeError("Expected two paragraphs");
        }
        const { lineHeight, ascent, descent } = lastLineOf(empty);
        expect(lastLineOf(blank)).toMatchObject({
          lineHeight,
          ascent,
          descent,
        });
      },
    ),
    { id: "a blank last line takes the height of its paragraph mark" },
  );
});
