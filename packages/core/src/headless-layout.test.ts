/**
 * The headless pipeline over real packages.
 *
 * Measurement is supplied by a fixed-width provider rather than the canvas
 * backend: the point of these assertions is that pagination runs with no DOM
 * at all, which a canvas-backed provider would quietly hide.
 */

import { afterAll, beforeEach, describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  buildRawPackage,
  SECTION,
  WORD_STYLES,
} from "./__tests__/documentShapes";
import {
  EXPECTED_CANCELLED_STYLE_TOGGLES,
  findStyleToggleRun,
  makeStyleToggleDefinitions,
  makeStyleToggleParagraph,
} from "./__tests__/styleToggleFlowFixture";
import { buildDisplayList } from "./display-list/build/buildDisplayList";
import type { DisplayPrimitive } from "./display-list/types";
import { createDocx } from "./docx/rezip";
import { NAMESPACES } from "./docx/xmlParser";
import { DEFAULT_FIELD_CLOCK } from "./fields/fieldClock";
import { installHeadlessMeasureProvider } from "./fonts/headlessMeasure";
import { layoutDocxHeadless } from "./headless-layout";
import { installFixedWidthProvider } from "./layout-engine/measure/__tests__/fixedWidthProvider";
import {
  hyphenationDictionaryStatus,
  resetHyphenationDictionaries,
} from "./layout-engine/measure/hyphenationDictionaries";
import { ptToPx } from "./layout-engine/measure/measureHelpers";
import { resetMeasureProvider } from "./layout-engine/measure/measureProvider";
import type { FlowBlock, Measure, ParagraphBlock } from "./layout-engine/types";
import { getPageTextFromLayout } from "./paged-layout/pageText";
import type { Paragraph, TableRow } from "./types/document";
import { createEmptyDocument } from "./utils/createDocument";

const FIXTURE = new URL(
  "../../../tests/visual/fixtures/sample.docx",
  import.meta.url,
);

const ARIMO_REGULAR = new URL(
  "../../fonts/fonts/arimo/files/arimo-latin-400-normal.woff",
  import.meta.url,
);

const loadFace = async (url: URL): Promise<Uint8Array | null> => {
  const file = Bun.file(url);
  return (await file.exists())
    ? new Uint8Array(await file.arrayBuffer())
    : null;
};

/** A floating picture at the right margin that text wraps around. */
const WRAPPED_PICTURE =
  '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="914400" cy="457200"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Picture"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
  '<pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPicture"/></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr>' +
  "</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";

const arimo = await loadFace(ARIMO_REGULAR);

describe.skipIf(arimo === null)(
  "layoutDocxHeadless with parsed font metrics",
  () => {
    test("paginates a real package with no canvas anywhere in the chain", async () => {
      // SAFETY: the suite is skipped when the face is absent.
      const face = arimo ?? new Uint8Array();
      const headless = installHeadlessMeasureProvider({ load: () => [face] });
      const bytes = await Bun.file(FIXTURE).arrayBuffer();

      const result = await layoutDocxHeadless(bytes);

      expect(result.isErr()).toBe(false);
      if (result.isErr()) {
        return;
      }
      expect(result.value.layout.pages.length).toBeGreaterThan(0);
      // Every face resolved, so the pagination is the authored one rather than
      // one measured against a stand-in.
      expect(headless.substitutions()).toHaveLength(0);
    });

    test("a justified hanging-indent list fills every non-final line to the right margin", async () => {
      // SAFETY: the suite is skipped when the face is absent.
      const face = arimo ?? new Uint8Array();
      installHeadlessMeasureProvider({ load: () => [face] });
      const bytes = await justifiedHangingListDocx();

      const result = await layoutDocxHeadless(bytes);
      expect(result.isErr()).toBe(false);
      if (result.isErr()) {
        return;
      }
      const { layout, blockLookup } = result.value;
      const page = layout.pages.at(0);
      expect(page).toBeDefined();
      if (page === undefined) {
        return;
      }
      const list = buildDisplayList({ layout, blockLookup });
      const lineEnds = new Map<number, number>();
      for (const primitive of list.pages.at(0)?.primitives ?? []) {
        if (primitive.kind !== "glyphRun") continue;
        const end =
          primitive.xPx +
          primitive.advancesPx.reduce((sum, advance) => sum + advance, 0);
        lineEnds.set(
          primitive.baselineYPx,
          Math.max(lineEnds.get(primitive.baselineYPx) ?? -Infinity, end),
        );
      }
      const baselines = [...lineEnds.keys()].sort((a, b) => a - b);
      expect(baselines.length).toBeGreaterThan(3);
      const rightEdge = page.size.w - page.margins.right;
      for (const baseline of baselines.slice(0, -1)) {
        expect(lineEnds.get(baseline) ?? 0).toBeCloseTo(rightEdge, 3);
      }
    });
  },
);

const WORDPROCESSING_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/**
 * One justified paragraph numbered `[1.]` with `w:ind left=851 hanging=851`,
 * the marker filling its hanging slot, in Arial (served by Arimo).
 */
const justifiedHangingListDocx = async (): Promise<ArrayBuffer> => {
  const text =
    "The committee reviews the proposal in detail and considers every comment raised by the members of the working group before it reaches a final decision on the matter. ".repeat(
      3,
    );
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>',
  );
  zip.set(
    "_rels/.rels",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.set(
    "word/_rels/document.xml.rels",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>',
  );
  zip.set(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${WORDPROCESSING_NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr></w:style></w:styles>`,
  );
  zip.set(
    "word/numbering.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${WORDPROCESSING_NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="[%1.]"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="851" w:hanging="851"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  );
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${WORDPROCESSING_NS}><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11907" w:h="16840"/><w:pgMar w:top="1701" w:right="1418" w:bottom="1418" w:left="1418" w:header="709" w:footer="431" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  );
  const bytes = await zip.generate({ compression: "store" });
  return bytes.buffer;
};

describe("layoutDocxHeadless", () => {
  test.each([
    { mode: 14, inset: 9 },
    { mode: 15, inset: 0 },
  ])(
    "aligns an implicit floating table in compatibility mode $mode",
    async ({ mode, inset }) => {
      installFixedWidthProvider();
      const bytes = await buildRawPackage({
        styles: null,
        body:
          '<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="margin" w:vertAnchor="text" w:tblpY="24"/>' +
          '<w:tblW w:type="dxa" w:w="1800"/><w:tblCellMar><w:left w:type="dxa" w:w="135"/></w:tblCellMar>' +
          '</w:tblPr><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid>' +
          "<w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
          "<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>" +
          SECTION(),
        parts: [
          {
            path: "word/settings.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
            relationshipType: "settings",
            relationshipId: "rIdSettings",
            body:
              `<w:settings ${WORDPROCESSING_NS}><w:compat>` +
              `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>` +
              "</w:compat></w:settings>",
          },
        ],
      });
      const result = await layoutDocxHeadless(bytes);
      if (result.isErr()) throw result.error;
      const page = result.value.layout.pages.at(0);
      const table = page?.fragments.find(
        (fragment) => fragment.kind === "table" && fragment.isFloating,
      );
      expect(table?.x).toBe((page?.margins.left ?? 0) - inset);
    },
  );

  test("text after spaced paragraphs keeps clear of both floating tables beside it", async () => {
    installFixedWidthProvider();
    const table = (position: string, text: string): string =>
      `<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="margin" ${position}/><w:tblW w:type="dxa" w:w="1800"/></w:tblPr>` +
      '<w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="9000" w:hRule="exact"/></w:trPr>' +
      `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
    const paragraph = (text: string): string =>
      '<w:p><w:pPr><w:spacing w:before="180" w:after="150"/></w:pPr>' +
      `<w:r><w:t>${text}</w:t></w:r></w:p>`;
    const bytes = await buildRawPackage({
      styles: null,
      body:
        table('w:vertAnchor="text" w:tblpXSpec="left" w:tblpY="1"', "Left") +
        paragraph("Between") +
        paragraph("Between") +
        table(
          'w:vertAnchor="page" w:tblpXSpec="right" w:tblpY="1800"',
          "Right",
        ) +
        paragraph("beside ".repeat(30).trim()) +
        SECTION(),
    });

    const result = await layoutDocxHeadless(bytes);
    if (result.isErr()) throw result.error;

    const lines = [...result.value.blockLookup.values()].flatMap(
      ({ block, measure }) =>
        block.kind === "paragraph" &&
        measure.kind === "paragraph" &&
        block.runs.some(
          (run) => run.kind === "text" && run.text.includes("beside"),
        )
          ? measure.lines
          : [],
    );
    expect(lines.length).toBeGreaterThan(0);
    for (const line of lines) {
      expect(line.leftOffset ?? 0).toBeGreaterThanOrEqual(110);
      expect(line.rightOffset ?? 0).toBeGreaterThanOrEqual(110);
    }
  });

  test.each([
    { name: "plain", picture: "" },
    { name: "with a wrapped picture", picture: WRAPPED_PICTURE },
  ])(
    "a kept paragraph $name that moves to the next page leaves the table's width behind",
    async ({ picture }) => {
      installFixedWidthProvider();
      const paragraph = (
        word: string,
        count: number,
        properties = "",
      ): string =>
        `<w:p><w:pPr>${properties}<w:spacing w:before="0" w:after="0"/></w:pPr>` +
        `${word === "host" ? picture : ""}<w:r><w:t>${`${word} `.repeat(count).trim()}</w:t></w:r></w:p>`;
      const bytes = await buildRawPackage({
        styles: null,
        body:
          '<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="margin" w:vertAnchor="text" w:tblpXSpec="left" w:tblpY="1"/><w:tblW w:type="dxa" w:w="1800"/></w:tblPr>' +
          '<w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="12800" w:hRule="exact"/></w:trPr>' +
          "<w:tc><w:p><w:r><w:t>Table</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
          paragraph("lead", 520) +
          paragraph("host", 250, "<w:keepLines/>") +
          SECTION(),
      });

      const result = await layoutDocxHeadless(bytes);
      if (result.isErr()) throw result.error;

      const { layout, blockLookup } = result.value;
      const placed = layout.pages.flatMap(({ fragments }, page) =>
        fragments.flatMap((fragment) => {
          const entry = blockLookup.get(String(fragment.blockId));
          return entry?.block.kind === "paragraph" &&
            entry.measure.kind === "paragraph" &&
            entry.block.runs.some(
              (run) => run.kind === "text" && run.text.includes("host"),
            )
            ? [{ page, lines: entry.measure.lines }]
            : [];
        }),
      );
      expect(placed.map(({ page }) => page)).toEqual([1]);
      const lines = placed.flatMap((entry) => entry.lines);
      expect(lines.length).toBeGreaterThan(5);
      expect(lines.map((line) => line.leftOffset ?? 0)).toEqual(
        lines.map(() => 0),
      );
      expect(lines.some((line) => (line.rightOffset ?? 0) > 0)).toBe(
        picture !== "",
      );
    },
  );

  test("paginates a real package with no DOM", async () => {
    installFixedWidthProvider();
    const bytes = await Bun.file(FIXTURE).arrayBuffer();

    const result = await layoutDocxHeadless(bytes);

    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    const { layout, blockLookup, proseDoc } = result.value;
    expect(layout.pages.length).toBeGreaterThan(0);
    expect(layout.pages.at(0)?.size.w).toBeGreaterThan(0);
    expect(blockLookup.size).toBeGreaterThan(0);

    // Every fragment must resolve to a block and a measure, or a painter has
    // nothing to paint it from.
    for (const page of layout.pages) {
      for (const fragment of page.fragments) {
        expect(blockLookup.has(String(fragment.blockId))).toBe(true);
      }
    }

    expect(
      getPageTextFromLayout({ layout, doc: proseDoc, page: 1 })?.length ?? 0,
    ).toBeGreaterThan(0);
  });

  test("resolves the complete character-style toggle cascade in body layout", async () => {
    installFixedWidthProvider();
    const styles = makeStyleToggleDefinitions();
    const document = createEmptyDocument();
    document.package.styles = styles;
    document.package.document.content = [makeStyleToggleParagraph()];

    const result = await layoutDocxHeadless(await createDocx(document));

    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    const blocks = [...result.value.blockLookup.values()].map(
      ({ block }) => block,
    );
    expect(findStyleToggleRun(blocks)).toMatchObject(
      EXPECTED_CANCELLED_STYLE_TOGGLES,
    );
  });

  test("paints adjacent cell text on the measured baseline with contextual spacing", async () => {
    installFixedWidthProvider();
    const document = createEmptyDocument();
    document.package.document.content = [
      {
        type: "table",
        columnWidths: [1_200, 1_200],
        rows: [
          {
            type: "tableRow",
            cells: [
              {
                type: "tableCell",
                content: [
                  {
                    type: "paragraph",
                    content: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Left" }],
                      },
                    ],
                  },
                ],
              },
              {
                type: "tableCell",
                content: [
                  {
                    type: "paragraph",
                    formatting: { contextualSpacing: true, spaceBefore: 90 },
                    content: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Right" }],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    ];
    const result = await layoutDocxHeadless(await createDocx(document));
    if (result.isErr()) {
      throw result.error;
    }
    const { layout, blockLookup, documentFeatures, furniture, embeddedFonts } =
      result.value;
    const display = buildDisplayList({
      layout,
      blockLookup,
      documentFeatures,
      embeddedFonts,
      ...furniture,
    });
    const glyphs = display.pages
      .at(0)
      ?.primitives.filter((primitive) => primitive.kind === "glyphRun");
    const left = glyphs?.find((glyph) => glyph.text === "Left");
    const right = glyphs?.find((glyph) => glyph.text === "Right");

    expect(left).toBeDefined();
    expect(right?.baselineYPx).toBe(left?.baselineYPx);
  });

  test("fits an equation using the plain text painted by the display list", async () => {
    installFixedWidthProvider();
    const numerator = "ABCDEFGHIJ";
    const denominator = "KLMNOPQRST";
    const result = await layoutDocxHeadless(
      await buildRawPackage({
        styles: null,
        body: `<w:p><w:r><w:t>BeforeText</w:t></w:r>
          <m:oMath xmlns:m="${NAMESPACES.m}"><m:f>
          <m:num><m:r><m:t>${numerator}</m:t></m:r></m:num>
          <m:den><m:r><m:t>${denominator}</m:t></m:r></m:den>
          </m:f></m:oMath></w:p>
          <w:sectPr><w:pgSz w:w="3450" w:h="6000"/>
          <w:pgMar w:left="600" w:right="600" w:top="600" w:bottom="600"/></w:sectPr>`,
      }),
    );
    if (result.isErr()) throw result.error;
    const { layout, blockLookup } = result.value;
    const list = buildDisplayList({ layout, blockLookup });
    const glyphs = list.pages
      .at(0)
      ?.primitives.filter((primitive) => primitive.kind === "glyphRun");
    const prefix = glyphs?.find((glyph) => glyph.text === "BeforeText");
    const equation = glyphs?.find((glyph) => glyph.text.includes(numerator));
    if (!prefix || !equation) throw new Error("Expected both painted runs");
    expect(equation.text).toContain(denominator);
    expect(equation.baselineYPx).toBeGreaterThan(prefix.baselineYPx);
  });

  test("honors final-section vertical alignment after DOCX serialization", async () => {
    installFixedWidthProvider();
    const document = createEmptyDocument({ initialText: "Centered" });
    document.package.document.finalSectionProperties = {
      ...document.package.document.finalSectionProperties,
      verticalAlign: "center",
    };

    const result = await layoutDocxHeadless(await createDocx(document));

    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    const page = result.value.layout.pages.at(0);
    const paragraph = page?.fragments.find(({ kind }) => kind === "paragraph");
    expect(page).toBeDefined();
    expect(paragraph).toBeDefined();
    if (page === undefined || paragraph === undefined) {
      return;
    }
    expect(paragraph.y).toBeGreaterThan(page.margins.top);
    expect(paragraph.y + paragraph.height).toBeCloseTo(
      page.size.h - page.margins.bottom - (paragraph.y - page.margins.top),
    );
  });

  test.each([
    [
      14,
      [450, 450],
      [
        [0, 1],
        [0, 1, 2],
      ],
    ],
    [15, [450, 450], [[], [0, 1, 2]]],
    [14, [600, 600], [[0], [1, 2]]],
    [15, [600, 600], [[], [0, 1, 2]]],
    [14, [750, 750, 750], [[0], [1, 2, 3]]],
    [15, [750, 750, 750], [[], [0, 1], [2, 3]]],
  ] as const)(
    "admits leading table headers in compatibility mode %i at row heights %j",
    async (mode, headerHeights, expected) => {
      installFixedWidthProvider();
      const document = createEmptyDocument();
      document.package.settings = { compatibilityMode: mode };
      // A 120px body with 70px remaining below the leading paragraph.
      document.package.document.finalSectionProperties = {
        pageWidth: 4_500,
        pageHeight: 2_100,
        marginTop: 150,
        marginRight: 150,
        marginBottom: 150,
        marginLeft: 150,
      };
      const row = (height: number, header: boolean): TableRow => ({
        type: "tableRow",
        formatting: {
          height: { value: height, type: "dxa" },
          heightRule: "exact",
          ...(header ? { header: true } : {}),
        },
        cells: [
          {
            type: "tableCell",
            content: [{ type: "paragraph", content: [] }],
          },
        ],
      });
      document.package.document.content = [
        {
          type: "paragraph",
          formatting: {
            spaceBefore: 0,
            spaceAfter: 0,
            lineSpacing: 750,
            lineSpacingRule: "exact",
          },
          content: [{ type: "run", content: [{ type: "text", text: "Lead" }] }],
        },
        {
          type: "table",
          columnWidths: [2_400],
          rows: [
            ...headerHeights.map((height) => row(height, true)),
            row(300, false),
          ],
        },
      ];

      const result = await layoutDocxHeadless(await createDocx(document));
      if (result.isErr()) {
        throw result.error;
      }
      const rowsByPage = result.value.layout.pages.map(({ fragments }) =>
        fragments.flatMap((fragment) => {
          if (fragment.kind !== "table") {
            return [];
          }
          const repeated = Array.from(
            { length: fragment.headerRowCount ?? 0 },
            (_, index) => index,
          );
          const original = Array.from(
            { length: fragment.toRow - fragment.fromRow },
            (_, index) => fragment.fromRow + index,
          );
          return [...repeated, ...original];
        }),
      );

      expect(rowsByPage).toEqual(expected);
    },
  );

  test("forwards styles through top-level header, footer, and footnote layout", async () => {
    installFixedWidthProvider();
    const styles = makeStyleToggleDefinitions();
    const document = createEmptyDocument();
    document.package.styles = styles;
    document.package.document.content = [
      {
        type: "paragraph",
        content: [
          { type: "run", content: [{ type: "text", text: "Body" }] },
          { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
        ],
      },
    ];
    document.package.footnotes = [
      {
        type: "footnote",
        id: 1,
        noteType: "normal",
        content: [makeStyleToggleParagraph()],
      },
    ];
    document.package.headers = new Map([
      [
        "rIdHeader",
        {
          type: "header",
          hdrFtrType: "default",
          content: [makeStyleToggleParagraph()],
        },
      ],
    ]);
    document.package.footers = new Map([
      [
        "rIdFooter",
        {
          type: "footer",
          hdrFtrType: "default",
          content: [makeStyleToggleParagraph()],
        },
      ],
    ]);

    const result = await layoutDocxHeadless(await createDocx(document));

    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    expect(
      findStyleToggleRun(
        result.value.furniture.headerContentByRId?.get("rIdHeader")?.blocks ??
          [],
      ),
    ).toMatchObject(EXPECTED_CANCELLED_STYLE_TOGGLES);
    expect(
      findStyleToggleRun(
        result.value.furniture.footerContentByRId?.get("rIdFooter")?.blocks ??
          [],
      ),
    ).toMatchObject(EXPECTED_CANCELLED_STYLE_TOGGLES);
    expect(
      findStyleToggleRun(
        result.value.furniture.footnoteContentById?.get(1)?.blocks ?? [],
      ),
    ).toMatchObject(EXPECTED_CANCELLED_STYLE_TOGGLES);
  });

  test("continues a long footnote on the next page instead of moving its reference", async () => {
    installFixedWidthProvider();
    const paragraph = (text: string, noteId?: number): Paragraph => ({
      type: "paragraph",
      content: [
        { type: "run", content: [{ type: "text", text }] },
        ...(noteId === undefined
          ? []
          : [
              {
                type: "run" as const,
                content: [{ type: "footnoteRef" as const, id: noteId }],
              },
            ]),
      ],
    });
    const document = createEmptyDocument();
    // The reference halfway down the first page; its note two thirds of a page.
    document.package.document.content = Array.from({ length: 60 }, (_, index) =>
      paragraph(`Body ${index}`, index === 20 ? 1 : undefined),
    );
    document.package.footnotes = [
      {
        type: "footnote",
        id: 1,
        noteType: "normal",
        content: Array.from({ length: 36 }, (_, index) =>
          paragraph(`Note line ${index}`),
        ),
      },
    ];

    const result = await layoutDocxHeadless(await createDocx(document));

    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    const [first, second] = result.value.layout.pages;
    expect(first?.footnoteIds).toEqual([1]);
    const head = first?.footnoteWindows?.at(0);
    expect(head?.from).toBe(0);
    expect(head?.to ?? 0).toBeGreaterThan(0);
    // The rest opens the next page's note area.
    expect(second?.footnoteIds?.at(0)).toBe(1);
    expect(second?.footnoteWindows?.at(0)?.from).toBe(head?.to);
    expect(second?.footnoteWindows?.at(0)?.to).toBe(
      result.value.furniture.footnoteContentById?.get(1)?.height,
    );
  });

  test("refuses to lay out when no measurement backend is installed", async () => {
    resetMeasureProvider();
    const bytes = await Bun.file(FIXTURE).arrayBuffer();

    const result = await layoutDocxHeadless(bytes);

    expect(result.isErr()).toBe(true);
    if (result.isErr()) {
      expect(result.error.message).toContain("MeasureProvider");
    }
  });

  test("reports no unpaginated story: every story is laid out", async () => {
    installFixedWidthProvider();
    const bytes = await Bun.file(FIXTURE).arrayBuffer();

    const result = await layoutDocxHeadless(bytes);

    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    // Headers, footers and footnotes are furniture; endnotes paginate with the body.
    expect(result.value.unsupported).toEqual([]);
  });
});

const STORY_FIXTURE = new URL(
  "../../../tests/visual/fixtures/docx-editor-demo.docx",
  import.meta.url,
);

const EMBEDDED_FONT_FIXTURE = new URL(
  "../../../tests/visual/fixtures/mixed-script-font-sample.docx",
  import.meta.url,
);

const glyphTextOf = (primitives: readonly DisplayPrimitive[]): string[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return [primitive.text];
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        return glyphTextOf(primitive.children);
      default:
        return [];
    }
  });

describe("layoutDocxHeadless furniture", () => {
  test("running headers resolve the first and last styled paragraphs on the physical page", async () => {
    installFixedWidthProvider();
    const heading = (text: string) =>
      `<w:p><w:pPr><w:pStyle w:val="ChapterTitle"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    const field = (switches: string, cached: string, attrs = "") =>
      `<w:fldSimple w:instr="STYLEREF &quot;Chapter Title&quot;${switches}"${attrs}><w:r><w:t>${cached}</w:t></w:r></w:fldSimple>`;
    const bytes = await buildRawPackage({
      body: [
        "<w:p><w:r><w:t>Contents</w:t></w:r></w:p>",
        pageBreak,
        heading("Formation"),
        heading("Performance"),
        pageBreak,
        "<w:p><w:r><w:t>Procedure</w:t></w:r></w:p>",
        pageBreak,
        heading("Remedies"),
        SECTION('<w:headerReference w:type="default" r:id="rIdRunning"/>'),
      ].join(""),
      styles: WORD_STYLES.replace(
        "</w:styles>",
        '<w:style w:type="paragraph" w:styleId="ChapterTitle"><w:name w:val="Chapter Title"/><w:basedOn w:val="Normal"/></w:style></w:styles>',
      ),
      parts: [
        {
          path: "word/header1.xml",
          contentType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
          relationshipType: "header",
          relationshipId: "rIdRunning",
          body: `<w:hdr ${WORDPROCESSING_NS}><w:p>${field("", "Stale")}${field(" \\l", "Cached")}${field("", "Pinned", ' w:fldLock="true"')}</w:p></w:hdr>`,
        },
      ],
    });
    const result = await layoutDocxHeadless(bytes);
    if (result.isErr()) {
      throw result.error;
    }
    const { layout, blockLookup, furniture } = result.value;
    const list = buildDisplayList({ layout, blockLookup, ...furniture });

    expect(
      list.pages.map((page) => glyphTextOf(page.primitives).slice(0, 3)),
    ).toEqual([
      ["Formation", "Formation", "Pinned"],
      ["Formation", "Performance", "Pinned"],
      ["Performance", "Performance", "Pinned"],
      ["Remedies", "Remedies", "Pinned"],
    ]);
  });

  test("converts the package's header and footer parts without an editing view", async () => {
    installFixedWidthProvider();
    const bytes = await Bun.file(STORY_FIXTURE).arrayBuffer();

    const result = await layoutDocxHeadless(bytes, {
      clock: {
        ...DEFAULT_FIELD_CLOCK,
        instant: new Date("2026-01-01T00:00:00Z"),
      },
    });

    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    const { furniture, layout } = result.value;
    expect(furniture.headerContentByRId?.size ?? 0).toBeGreaterThan(0);
    expect(furniture.footerContentByRId?.size ?? 0).toBeGreaterThan(0);
    for (const content of furniture.headerContentByRId ?? []) {
      expect(content[1].blocks.length).toBeGreaterThan(0);
      expect(content[1].height).toBeGreaterThan(0);
    }
    // The stories are selected per page from the layout's own section refs.
    expect(
      layout.pages.every((page) => page.headerFooterRefs !== undefined),
    ).toBe(true);
  });

  test("the display list paints the header on every page and the footer's own page number", async () => {
    installFixedWidthProvider();
    const bytes = await Bun.file(STORY_FIXTURE).arrayBuffer();

    const result = await layoutDocxHeadless(bytes, {
      clock: {
        ...DEFAULT_FIELD_CLOCK,
        instant: new Date("2026-01-01T00:00:00Z"),
      },
    });
    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    const { layout, blockLookup, furniture, documentFeatures, embeddedFonts } =
      result.value;
    const list = buildDisplayList({
      layout,
      blockLookup,
      documentFeatures,
      embeddedFonts,
      ...furniture,
    });

    expect(list.pages.length).toBeGreaterThan(1);
    for (const [index, page] of list.pages.entries()) {
      const texts = glyphTextOf(page.primitives);
      expect(texts.some((text) => text.includes("Project Charter"))).toBe(true);
      // The footer's `PAGE` field resolves against the page it paints on.
      expect(texts).toContain(String(index + 1));
    }
    // Nothing was withheld, so nothing is named.
    expect(list.unsupported).toEqual([]);
  });

  test("an embedded face travels with its bytes", async () => {
    installFixedWidthProvider();
    const bytes = await Bun.file(EMBEDDED_FONT_FIXTURE).arrayBuffer();

    const result = await layoutDocxHeadless(bytes);
    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    expect(result.value.embeddedFonts.length).toBeGreaterThan(0);

    const list = buildDisplayList({
      layout: result.value.layout,
      blockLookup: result.value.blockLookup,
      documentFeatures: result.value.documentFeatures,
      embeddedFonts: result.value.embeddedFonts,
      ...result.value.furniture,
    });
    const embedded = list.fonts.flatMap((face) =>
      face.embedded === undefined ? [] : [face.embedded],
    );
    expect(embedded.length).toBeGreaterThan(0);
    expect(embedded.at(0)?.bytes.byteLength ?? 0).toBeGreaterThan(0);
    // One face, one binary: the table interns by id.
    expect(new Set(embedded.map((face) => face.id)).size).toBe(embedded.length);
  });
});

describe("layoutDocxHeadless automatic hyphenation", () => {
  const HYPHENATED_TEXT = `${"nejneobhospodářovávatelnější ".repeat(40)}konec`;

  const HYPHENATED_PARAGRAPH = {
    type: "paragraph",
    content: [
      {
        type: "run",
        formatting: { language: { val: "cs-CZ" } },
        content: [{ type: "text", text: HYPHENATED_TEXT }],
      },
    ],
  } as const satisfies Paragraph;

  type HyphenationDocxOptions = {
    autoHyphenation: boolean;
    /** The only story that carries the Czech run. */
    story: "body" | "header";
  };

  const hyphenationDocx = async ({
    autoHyphenation,
    story,
  }: HyphenationDocxOptions): Promise<ArrayBuffer> => {
    const document = createEmptyDocument({ initialText: "Body" });
    if (story === "body") {
      document.package.document.content = [HYPHENATED_PARAGRAPH];
    } else {
      document.package.headers = new Map([
        [
          "rIdHeader",
          {
            type: "header",
            hdrFtrType: "default",
            content: [HYPHENATED_PARAGRAPH],
          },
        ],
      ]);
    }
    // The serializer does not write `w:autoHyphenation`; patch it into the part.
    document.package.settings = { ...document.package.settings };
    const zip = await ZipArchive.read(await createDocx(document));
    const settings = (await zip.entry("word/settings.xml")?.text()) ?? "";
    expect(settings).toMatch(/<w:settings[^>]*>/u);
    zip.set(
      "word/settings.xml",
      autoHyphenation
        ? settings.replace(/(<w:settings[^>]*>)/u, "$1<w:autoHyphenation/>")
        : settings,
    );
    return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
  };

  const countHyphenatedLines = (measures: readonly Measure[]): number =>
    measures.reduce(
      (count, measure) =>
        count +
        (measure.kind === "paragraph"
          ? measure.lines.filter(
              (line) => line.discretionaryHyphen !== undefined,
            ).length
          : 0),
      0,
    );

  const hyphenatedLineCount = (
    result: Awaited<ReturnType<typeof layoutDocxHeadless>>,
  ): number =>
    result.isErr()
      ? -1
      : countHyphenatedLines(
          [...result.value.blockLookup.values()].map(({ measure }) => measure),
        );

  beforeEach(() => {
    resetHyphenationDictionaries();
  });

  afterAll(() => {
    resetHyphenationDictionaries();
  });

  test("loads the dictionaries a pass lacked and lays out again", async () => {
    installFixedWidthProvider();

    const result = await layoutDocxHeadless(
      await hyphenationDocx({ autoHyphenation: true, story: "body" }),
    );

    expect(result.isErr()).toBe(false);
    expect(hyphenatedLineCount(result)).toBeGreaterThan(0);
    expect(hyphenationDictionaryStatus("cs")).toBe("loaded");
    expect(hyphenationDictionaryStatus("en-us")).toBe("unloaded");
  });

  test("finds a language that only a header uses", async () => {
    installFixedWidthProvider();

    const result = await layoutDocxHeadless(
      await hyphenationDocx({ autoHyphenation: true, story: "header" }),
    );

    expect(result.isErr()).toBe(false);
    if (result.isErr()) {
      return;
    }
    expect(hyphenationDictionaryStatus("cs")).toBe("loaded");
    expect(
      countHyphenatedLines(
        result.value.furniture.headerContentByRId?.get("rIdHeader")?.measures ??
          [],
      ),
    ).toBeGreaterThan(0);
  });

  test("a document without automatic hyphenation loads no dictionary", async () => {
    installFixedWidthProvider();

    const result = await layoutDocxHeadless(
      await hyphenationDocx({ autoHyphenation: false, story: "body" }),
    );

    expect(result.isErr()).toBe(false);
    expect(hyphenatedLineCount(result)).toBe(0);
    expect(hyphenationDictionaryStatus("cs")).toBe("unloaded");
  });
});

describe("footnote separator story", () => {
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  /** A footnotes part whose `w:separator` paragraph carries `separatorPPr`. */
  const footnotesPart = (separatorPPr: string) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W}">` +
    `<w:footnote w:type="separator" w:id="-1"><w:p>${separatorPPr}<w:r><w:separator/></w:r></w:p></w:footnote>` +
    `<w:footnote w:type="continuationSeparator" w:id="0"><w:p>${separatorPPr}<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
    `<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/><w:spacing w:after="0"/></w:pPr>` +
    `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>` +
    `<w:r><w:t xml:space="preserve"> Note.</w:t></w:r></w:p></w:footnote></w:footnotes>`;
  const layoutWithSeparator = async (separatorPPr: string) => {
    installFixedWidthProvider();
    const bytes = await buildRawPackage({
      styles: WORD_STYLES,
      body:
        `<w:p><w:r><w:t>Cited</w:t></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>` +
        `<w:footnoteReference w:id="1"/></w:r></w:p>${SECTION()}`,
      parts: [
        {
          path: "word/footnotes.xml",
          contentType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
          relationshipType: "footnotes",
          relationshipId: "rIdFootnotes",
          body: footnotesPart(separatorPPr),
        },
      ],
    });
    const result = await layoutDocxHeadless(bytes);
    if (result.isErr()) {
      throw new Error("layout failed");
    }
    const page = result.value.layout.pages[0];
    if (page === undefined) {
      throw new Error("no page");
    }
    return page;
  };

  test("reserves the separator paragraph's line and its space after from the cascade", async () => {
    // The styles' paragraph defaults give 8pt after and 259/240 line spacing.
    const inherited = await layoutWithSeparator("");
    const single = await layoutWithSeparator(
      '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>',
    );

    expect(single.footnoteSeparator?.height).toBeGreaterThan(12);
    expect(inherited.footnoteSeparator?.height).toBeGreaterThan(
      (single.footnoteSeparator?.height ?? 0) + ptToPx(8) - 0.01,
    );
    // The inherited space after lies above the first note.
    expect(
      (inherited.footnoteReservedHeight ?? 0) -
        (single.footnoteReservedHeight ?? 0),
    ).toBeGreaterThan(ptToPx(8) - 0.01);
    expect(
      (inherited.footnoteReservedHeight ?? 0) -
        (single.footnoteReservedHeight ?? 0),
    ).toBeCloseTo(
      (inherited.footnoteSeparator?.height ?? 0) -
        (single.footnoteSeparator?.height ?? 0),
      5,
    );
    // The rule crosses the middle of the separator's first line.
    expect(single.footnoteSeparator?.ruleTop).toBeLessThan(
      single.footnoteSeparator?.height ?? 0,
    );
  });

  test("a page continuing a note opens its area with the continuation separator story", async () => {
    installFixedWidthProvider();
    const single =
      '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>';
    const noteParagraphs = Array.from(
      { length: 36 },
      (_, index) =>
        `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/><w:spacing w:after="0"/></w:pPr>` +
        `<w:r><w:t>Note line ${String(index)}</w:t></w:r></w:p>`,
    ).join("");
    const layOut = async (continuationPPr: string) => {
      const bytes = await buildRawPackage({
        styles: WORD_STYLES,
        body:
          Array.from(
            { length: 60 },
            (_, index) =>
              `<w:p><w:r><w:t>Body ${String(index)}</w:t></w:r>${
                index === 20
                  ? '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'
                  : ""
              }</w:p>`,
          ).join("") + SECTION(),
        parts: [
          {
            path: "word/footnotes.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
            relationshipType: "footnotes",
            relationshipId: "rIdFootnotes",
            body:
              `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W}">` +
              `<w:footnote w:type="separator" w:id="-1"><w:p>${single}<w:r><w:separator/></w:r></w:p></w:footnote>` +
              `<w:footnote w:type="continuationSeparator" w:id="0"><w:p>${continuationPPr}<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
              `<w:footnote w:id="1">${noteParagraphs}</w:footnote></w:footnotes>`,
          },
        ],
      });
      const result = await layoutDocxHeadless(bytes);
      if (result.isErr()) {
        throw new Error("layout failed");
      }
      return result.value.layout.pages;
    };

    const plain = await layOut(single);
    const spaced = await layOut(
      '<w:pPr><w:spacing w:before="480" w:after="240" w:line="240" w:lineRule="auto"/></w:pPr>',
    );
    const [plainFirst, plainSecond] = plain;
    const [spacedFirst, spacedSecond] = spaced;

    // The note continues onto the second page either way.
    expect(plainSecond?.footnoteWindows?.at(0)?.from ?? 0).toBeGreaterThan(0);
    expect(spacedSecond?.footnoteWindows?.at(0)?.from ?? 0).toBeGreaterThan(0);
    // The reference's page opens with the separator story in both.
    expect(spacedFirst?.footnoteSeparator).toEqual(
      plainFirst?.footnoteSeparator,
    );
    // The continued page opens with the continuation story and its spacing.
    expect(
      (spacedSecond?.footnoteSeparator?.height ?? 0) -
        (plainSecond?.footnoteSeparator?.height ?? 0),
    ).toBeCloseTo(ptToPx(36), 5);
    expect(spacedSecond?.footnoteSeparator?.ruleTop ?? 0).toBeGreaterThan(
      ptToPx(24) - 0.01,
    );
  });
});

describe("layoutDocxHeadless justification compatibility", () => {
  // At 12pt with the fixed-width provider, each character is 8px wide and the
  // 200px measure fits 25 characters. The eighth word pushes line 1 to 208px
  // (8px overflow across 56px of spaces), which modern mode (compatibilityMode
  // >= 15) contracts onto line 1 (2 lines total) while legacy mode wraps
  // strictly (3 lines total).
  const JUSTIFIED_TEXT = "a b c d e fgh ijkl mnopqrs zzzzzzzzzzzzzzzzzzzz";
  const JUSTIFIED_PARAGRAPH =
    `<w:p><w:pPr><w:jc w:val="both"/></w:pPr>` +
    `<w:r><w:rPr><w:sz w:val="24"/></w:rPr>` +
    `<w:t>${JUSTIFIED_TEXT}</w:t></w:r></w:p>`;
  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

  type StoryEntry = { block: ParagraphBlock; measure: Measure };

  const findJustifiedEntry = (
    entries: readonly { block: FlowBlock; measure: Measure }[],
  ): StoryEntry | undefined => {
    for (const entry of entries) {
      if (
        entry.block.kind === "paragraph" &&
        entry.block.runs.some(
          (run) => run.kind === "text" && run.text === JUSTIFIED_TEXT,
        )
      ) {
        return { block: entry.block, measure: entry.measure };
      }
    }
    return undefined;
  };

  const zipBlocksAndMeasures = (
    story:
      | {
          readonly blocks: readonly FlowBlock[];
          readonly measures: readonly Measure[];
        }
      | undefined,
  ): { block: FlowBlock; measure: Measure }[] =>
    (story?.blocks ?? []).flatMap((block, index) => {
      const measure = story?.measures.at(index);
      return measure === undefined ? [] : [{ block, measure }];
    });

  const summarizeStory = (entry: StoryEntry | undefined) => ({
    compatibility: entry?.block.attrs?.justificationCompatibility,
    lines: entry?.measure.kind === "paragraph" ? entry.measure.lines.length : 0,
  });

  test.each([
    {
      label: "omitted compatibilityMode (legacy)",
      mode: undefined,
      expectedCompatibility: { type: "legacy" as const },
      expectedLines: 3,
    },
    {
      label: "compatibilityMode 14 (legacy)",
      mode: 14,
      expectedCompatibility: { type: "legacy" as const },
      expectedLines: 3,
    },
    {
      label: "compatibilityMode 15 (modern)",
      mode: 15,
      expectedCompatibility: undefined,
      expectedLines: 2,
    },
  ])(
    "forwards justification compatibility to body, headers, footers, and notes for $label",
    async ({ mode, expectedCompatibility, expectedLines }) => {
      installFixedWidthProvider();
      const bytes = await buildRawPackage({
        styles: null,
        body:
          JUSTIFIED_PARAGRAPH +
          '<w:p><w:r><w:t>Refs</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>' +
          '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/>' +
          '<w:footerReference w:type="default" r:id="rIdFooter"/>' +
          '<w:pgSz w:w="4500" w:h="6000"/>' +
          '<w:pgMar w:top="750" w:right="750" w:bottom="750" w:left="750" w:header="300" w:footer="300" w:gutter="0"/>' +
          "</w:sectPr>",
        parts: [
          {
            path: "word/header1.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
            relationshipType: "header",
            relationshipId: "rIdHeader",
            body: `${XML_DECL}<w:hdr ${WORDPROCESSING_NS}>${JUSTIFIED_PARAGRAPH}</w:hdr>`,
          },
          {
            path: "word/footer1.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
            relationshipType: "footer",
            relationshipId: "rIdFooter",
            body: `${XML_DECL}<w:ftr ${WORDPROCESSING_NS}>${JUSTIFIED_PARAGRAPH}</w:ftr>`,
          },
          {
            path: "word/footnotes.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
            relationshipType: "footnotes",
            relationshipId: "rIdFootnotes",
            body:
              `${XML_DECL}<w:footnotes ${WORDPROCESSING_NS}>` +
              '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
              '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
              `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r></w:p>${JUSTIFIED_PARAGRAPH}</w:footnote>` +
              "</w:footnotes>",
          },
          {
            path: "word/endnotes.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
            relationshipType: "endnotes",
            relationshipId: "rIdEndnotes",
            body:
              `${XML_DECL}<w:endnotes ${WORDPROCESSING_NS}>` +
              '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>' +
              '<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>' +
              `<w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r></w:p>${JUSTIFIED_PARAGRAPH}</w:endnote>` +
              "</w:endnotes>",
          },
          ...(mode === undefined
            ? []
            : [
                {
                  path: "word/settings.xml",
                  contentType:
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
                  relationshipType: "settings",
                  relationshipId: "rIdSettings",
                  body:
                    `${XML_DECL}<w:settings ${WORDPROCESSING_NS}><w:compat>` +
                    `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/>` +
                    "</w:compat></w:settings>",
                },
              ]),
        ],
      });

      const result = await layoutDocxHeadless(bytes);
      expect(result.isErr()).toBe(false);
      if (result.isErr()) {
        return;
      }

      const { blockLookup, furniture } = result.value;
      const lookupEntries = [...blockLookup.values()];
      const expected = {
        compatibility: expectedCompatibility,
        lines: expectedLines,
      };

      expect({
        body: summarizeStory(
          findJustifiedEntry(
            lookupEntries.filter(({ noteStory }) => noteStory === undefined),
          ),
        ),
        header: summarizeStory(
          findJustifiedEntry(
            zipBlocksAndMeasures(
              furniture.headerContentByRId?.get("rIdHeader"),
            ),
          ),
        ),
        footer: summarizeStory(
          findJustifiedEntry(
            zipBlocksAndMeasures(
              furniture.footerContentByRId?.get("rIdFooter"),
            ),
          ),
        ),
        footnote: summarizeStory(
          findJustifiedEntry(
            zipBlocksAndMeasures(furniture.footnoteContentById?.get(1)),
          ),
        ),
        endnote: summarizeStory(
          findJustifiedEntry(
            lookupEntries.filter(
              ({ noteStory }) => noteStory?.kind === "endnote",
            ),
          ),
        ),
      }).toEqual({
        body: expected,
        header: expected,
        footer: expected,
        footnote: expected,
        endnote: expected,
      });
    },
  );

  test.each([
    {
      label: "compatibilityMode 14 (legacy)",
      mode: 14,
      expectedIndentCompatibility: { type: "legacy" as const },
      expectedSideBorderAlignment: undefined,
    },
    {
      label: "compatibilityMode 15 (modern)",
      mode: 15,
      expectedIndentCompatibility: undefined,
      expectedSideBorderAlignment: "gridCenter" as const,
    },
  ])(
    "forwards table indent compatibility to body and all stories for $label",
    async ({
      mode,
      expectedIndentCompatibility,
      expectedSideBorderAlignment,
    }) => {
      installFixedWidthProvider();
      const SAMPLE_TABLE =
        '<w:tbl><w:tblPr><w:tblInd w:w="360" w:type="dxa"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
        "<w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
      const bytes = await buildRawPackage({
        styles: null,
        body:
          SAMPLE_TABLE +
          '<w:p><w:r><w:t>Refs</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>' +
          '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/>' +
          '<w:footerReference w:type="default" r:id="rIdFooter"/>' +
          '<w:pgSz w:w="6000" w:h="8000"/>' +
          '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/>' +
          "</w:sectPr>",
        parts: [
          {
            path: "word/header1.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
            relationshipType: "header",
            relationshipId: "rIdHeader",
            body: `${XML_DECL}<w:hdr ${WORDPROCESSING_NS}>${SAMPLE_TABLE}</w:hdr>`,
          },
          {
            path: "word/footer1.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
            relationshipType: "footer",
            relationshipId: "rIdFooter",
            body: `${XML_DECL}<w:ftr ${WORDPROCESSING_NS}>${SAMPLE_TABLE}</w:ftr>`,
          },
          {
            path: "word/footnotes.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
            relationshipType: "footnotes",
            relationshipId: "rIdFootnotes",
            body:
              `${XML_DECL}<w:footnotes ${WORDPROCESSING_NS}>` +
              '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
              '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
              `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r></w:p>${SAMPLE_TABLE}</w:footnote>` +
              "</w:footnotes>",
          },
          {
            path: "word/endnotes.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
            relationshipType: "endnotes",
            relationshipId: "rIdEndnotes",
            body:
              `${XML_DECL}<w:endnotes ${WORDPROCESSING_NS}>` +
              '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>' +
              '<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>' +
              `<w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r></w:p>${SAMPLE_TABLE}</w:endnote>` +
              "</w:endnotes>",
          },
          {
            path: "word/settings.xml",
            contentType:
              "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
            relationshipType: "settings",
            relationshipId: "rIdSettings",
            body:
              `${XML_DECL}<w:settings ${WORDPROCESSING_NS}><w:compat>` +
              `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/>` +
              "</w:compat></w:settings>",
          },
        ],
      });

      const result = await layoutDocxHeadless(bytes);
      expect(result.isErr()).toBe(false);
      if (result.isErr()) {
        return;
      }

      const { blockLookup, furniture } = result.value;
      const lookupEntries = [...blockLookup.values()];
      const findTable = (blocks: readonly FlowBlock[]) =>
        blocks.find((block) => block.kind === "table");

      const bodyTable = findTable(
        lookupEntries
          .filter(({ noteStory }) => noteStory === undefined)
          .map(({ block }) => block),
      );
      const headerTable = findTable(
        furniture.headerContentByRId?.get("rIdHeader")?.blocks ?? [],
      );
      const footerTable = findTable(
        furniture.footerContentByRId?.get("rIdFooter")?.blocks ?? [],
      );
      const footnoteTable = findTable(
        furniture.footnoteContentById?.get(1)?.blocks ?? [],
      );
      const endnoteTable = findTable(
        lookupEntries
          .filter(({ noteStory }) => noteStory?.kind === "endnote")
          .map(({ block }) => block),
      );

      expect(bodyTable?.indentCompatibility).toEqual(
        expectedIndentCompatibility,
      );
      expect(bodyTable?.sideBorderAlignment).toBe(expectedSideBorderAlignment);
      expect(headerTable?.indentCompatibility).toEqual(
        expectedIndentCompatibility,
      );
      expect(footerTable?.indentCompatibility).toEqual(
        expectedIndentCompatibility,
      );
      expect(footnoteTable?.indentCompatibility).toEqual(
        expectedIndentCompatibility,
      );
      expect(endnoteTable?.indentCompatibility).toEqual(
        expectedIndentCompatibility,
      );
    },
  );

  test("honors splitPgBreakAndParaMark in headless body pagination", async () => {
    installFixedWidthProvider();
    const buildDoc = (split: boolean) =>
      buildRawPackage({
        styles: null,
        body:
          '<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>' +
          "<w:p><w:r><w:t>After</w:t></w:r></w:p>" +
          '<w:sectPr><w:pgSz w:w="6000" w:h="8000"/>' +
          '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/>' +
          "</w:sectPr>",
        parts: split
          ? [
              {
                path: "word/settings.xml",
                contentType:
                  "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
                relationshipType: "settings",
                relationshipId: "rIdSettings",
                body: `${XML_DECL}<w:settings ${WORDPROCESSING_NS}><w:compat><w:splitPgBreakAndParaMark/></w:compat></w:settings>`,
              },
            ]
          : [],
      });

    const withoutSplit = await layoutDocxHeadless(await buildDoc(false));
    const withSplit = await layoutDocxHeadless(await buildDoc(true));
    expect(withoutSplit.isErr()).toBe(false);
    expect(withSplit.isErr()).toBe(false);
    if (withoutSplit.isErr() || withSplit.isErr()) {
      return;
    }

    const afterFragmentY = (
      result: (typeof withoutSplit)["value"],
    ): number | undefined => {
      const page2 = result.layout.pages.at(1);
      return page2?.fragments.find((fragment) => {
        const entry = result.blockLookup.get(String(fragment.blockId));
        return (
          entry?.block.kind === "paragraph" &&
          entry.block.runs.some(
            (run) => run.kind === "text" && run.text === "After",
          )
        );
      })?.y;
    };

    const yWithoutSplit = afterFragmentY(withoutSplit.value);
    const yWithSplit = afterFragmentY(withSplit.value);
    expect(yWithoutSplit).toBeDefined();
    expect(yWithSplit).toBeDefined();
    expect(yWithSplit).toBeGreaterThan(
      yWithoutSplit ?? Number.POSITIVE_INFINITY,
    );
  });
});
