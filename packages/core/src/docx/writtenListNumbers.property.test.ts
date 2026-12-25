/**
 * List numbers a language writes (`ordinal`, `cardinalText`, `ordinalText`),
 * read from a package that states languages on the mark, its style, the
 * document defaults, the numbering level and the text.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildRawPackage } from "../__tests__/documentShapes";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { normalizeListModelRendering } from "./listModelNormalization";
import { parseDocx } from "./parser";

setDefaultTimeout(propertyTestTimeout(60_000));

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";

const FORMATS = ["ordinal", "cardinalText", "ordinalText"] as const;
type Format = (typeof FORMATS)[number];

const CARDINALS = ["One", "Two", "Three", "Four", "Five"];
const ORDINALS = ["First", "Second", "Third", "Fourth", "Fifth"];
const ENGLISH = ["1st", "2nd", "3rd", "4th", "5th"];

/** The text of `count` (1 to 5) by format and language. */
const written = (
  format: Format,
  language: string | undefined,
  count: number,
): string | undefined => {
  const primary = language?.split("-")[0];
  if (format === "ordinal") {
    if (primary === "cs" || primary === "de") return `${count}.`;
    if (primary === "fr") return count === 1 ? "1er" : `${count}e`;
    return ENGLISH[count - 1];
  }
  if (primary !== "en") return String(count);
  return (format === "cardinalText" ? CARDINALS : ORDINALS)[count - 1];
};

const language = fc.option(
  fc.constantFrom("en-US", "en-GB", "cs-CZ", "de-DE", "fr-FR", "sk-SK"),
  { nil: undefined },
);
const lang = (value: string | undefined): string =>
  value === undefined ? "" : `<w:lang w:val="${value}"/>`;

test("a list number is written in the language of its paragraph mark", async () => {
  await assertProperty(
    fc.asyncProperty(
      fc.record({
        format: fc.constantFrom(...FORMATS),
        defaults: language,
        style: language,
        level: language,
        paragraphs: fc.array(
          fc.record({ mark: language, text: language, styled: fc.boolean() }),
          { minLength: 1, maxLength: 5 },
        ),
      }),
      async ({ format, defaults, style, level, paragraphs }) => {
        const body = paragraphs
          .map(
            ({ mark, text, styled }) =>
              `<w:p><w:pPr>${styled ? '<w:pStyle w:val="Article"/>' : ""}` +
              `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr>${lang(mark)}</w:rPr></w:pPr>` +
              `<w:r><w:rPr>${lang(text)}</w:rPr><w:t>Text</w:t></w:r></w:p>`,
          )
          .join("");
        const bytes = await buildRawPackage({
          body: `${body}<w:sectPr/>`,
          styles:
            `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>${lang(defaults)}</w:rPr></w:rPrDefault></w:docDefaults>` +
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
            `<w:style w:type="paragraph" w:styleId="Article"><w:name w:val="Article"/><w:basedOn w:val="Normal"/><w:rPr>${lang(style)}</w:rPr></w:style></w:styles>`,
          parts: [
            {
              path: "word/numbering.xml",
              contentType: `${CONTENT_TYPE}.numbering+xml`,
              relationshipType: "numbering",
              relationshipId: "rIdNumbering",
              body:
                `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>` +
                `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="Article %1:"/><w:rPr>${lang(level)}</w:rPr></w:lvl>` +
                '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
            },
          ],
        });
        const document = await parseDocx(new Uint8Array(bytes).buffer);
        const expected = paragraphs.map(
          ({ mark, styled }, index) =>
            `Article ${written(format, mark ?? (styled ? style : undefined) ?? defaults, index + 1)}:`,
        );
        const markersOf = ({ package: pkg }: typeof document) =>
          pkg.document.content.map((block) =>
            block.type === "paragraph"
              ? block.listRendering?.marker
              : undefined,
          );
        expect(markersOf(document)).toEqual(expected);
        expect(
          markersOf(normalizeListModelRendering(document).document),
        ).toEqual(expected);
        const { styles } = document.package;
        const options = styles === undefined ? {} : { styles };
        const painted = toFlowBlocks(toProseDoc(document, options), options)
          .filter((block) => block.kind === "paragraph")
          .map((block) => block.attrs?.listMarker);
        expect(painted).toEqual(expected);
      },
    ),
    { id: "a list number is written in the language of its paragraph mark" },
  );
});
