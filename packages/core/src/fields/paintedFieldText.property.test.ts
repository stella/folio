/**
 * A field paints the text its layout measured, in every story and on both
 * painters: the display list a PDF is written from and the editor's page
 * painter. Each generated package holds one field, in the body, a header, a
 * footer, a footnote or an endnote, between two marker words, so the painted
 * text is whatever either painter draws between them.
 *
 * A field painted once draws its measured text. A page number draws its own
 * page's value; in the body, where it is measured on the page it lands on,
 * that is also its measured text.
 */
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildDisplayList } from "../display-list/build/buildDisplayList";
import type { DisplayGlyphRun, DisplayPrimitive } from "../display-list/types";
import { installHeadlessMeasureProvider } from "../fonts/headlessMeasure";
import {
  type HeadlessLayoutResult,
  layoutDocxHeadless,
} from "../headless-layout";
import type {
  FlowBlock,
  Layout,
  Measure,
  MeasuredFieldText,
  Page,
} from "../layout-engine/types";
import {
  fakeDocument,
  type FakeElement,
} from "../layout-painter/__tests__/fakeDom";
import {
  type FootnoteRenderItem,
  renderFootnoteArea,
  renderPage,
} from "../layout-painter/renderPage";
import type { RenderContext } from "../layout-painter/renderUtils";
import { DEFAULT_FIELD_CLOCK } from "./fieldClock";
import { buildSectionPageCounts } from "./sectionPageCounts";

const WORDPROCESSING =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";

const OPEN_MARK = "AAQ";
const HEADING = "Target heading";
const CLOSE_MARK = "QBB";

const STORIES = ["body", "header", "footer", "footnote", "endnote"] as const;
type Story = (typeof STORIES)[number];

/** A per-page field's value on a page, written without the evaluator. */
type PageOracle = (page: Page, pages: readonly Page[]) => string;

const ROMAN = [
  [10, "X"],
  [9, "IX"],
  [5, "V"],
  [4, "IV"],
  [1, "I"],
] as const;
const toRoman = (value: number): string => {
  let rest = value;
  let text = "";
  for (const [step, numeral] of ROMAN) {
    while (rest >= step) {
      text += numeral;
      rest -= step;
    }
  }
  return text;
};

const PER_PAGE_FIELDS = {
  PAGE: (page) => String(page.logicalNumber),
  "PAGE \\* ROMAN": (page) => toRoman(page.logicalNumber),
  NUMPAGES: (_page, pages) => String(pages.length),
  SECTIONPAGES: (_page, pages) => String(pages.length),
  // The only heading is on the first page, so every page runs under it.
  'STYLEREF "Heading 1"': () => HEADING,
} as const satisfies Record<string, PageOracle>;

const ONCE_FIELDS = [
  'DATE \\@ "yyyy-MM-dd"',
  "TIME",
  "PAGEREF _Target \\h",
  "REF _Target",
  "SEQ Figure",
  "AUTHOR",
] as const;

const INSTRUCTIONS = [...Object.keys(PER_PAGE_FIELDS), ...ONCE_FIELDS];

const pageOracleFor = (instruction: string): PageOracle | undefined =>
  Object.entries(PER_PAGE_FIELDS).find(([name]) => name === instruction)?.[1];

type FieldCase = {
  readonly story: Story;
  readonly instruction: string;
  /** The field's cached result in the file. */
  readonly cached: string;
  readonly locked: boolean;
  readonly bodyPages: number;
  /** The body page holding the field, when it is in the body. */
  readonly fieldPage: number;
};

const escapeAttribute = (value: string): string =>
  value.replaceAll("&", "&amp;").replaceAll('"', "&quot;");

const fieldXml = ({ instruction, cached, locked }: FieldCase): string =>
  `<w:r><w:t>${OPEN_MARK}</w:t></w:r>` +
  `<w:fldSimple w:instr=" ${escapeAttribute(instruction)} "${locked ? ' w:fldLock="1"' : ""}>` +
  `<w:r><w:t>${cached}</w:t></w:r></w:fldSimple>` +
  `<w:r><w:t>${CLOSE_MARK}</w:t></w:r>`;

const paragraph = (content: string): string => `<w:p>${content}</w:p>`;
const text = (value: string): string =>
  `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';

/** A package with one field, in `field.story`, between the marker words. */
const packageWithField = async (field: FieldCase): Promise<ArrayBuffer> => {
  const inStory = (story: Story): string =>
    field.story === story ? fieldXml(field) : text("Plain");
  const body = Array.from({ length: field.bodyPages }, (_unused, page) => {
    const opening =
      page === 0
        ? paragraph(
            '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' +
              '<w:bookmarkStart w:id="0" w:name="_Target"/>' +
              text(HEADING) +
              '<w:bookmarkEnd w:id="0"/>',
          ) +
          paragraph(
            text("Noted") +
              '<w:r><w:footnoteReference w:id="1"/></w:r>' +
              '<w:r><w:endnoteReference w:id="1"/></w:r>',
          )
        : "";
    const fieldParagraph =
      field.story === "body" && page === field.fieldPage
        ? paragraph(fieldXml(field))
        : "";
    const closing =
      page < field.bodyPages - 1
        ? paragraph(text(`Page ${page + 1}`) + PAGE_BREAK)
        : paragraph(text(`Page ${page + 1}`));
    return opening + fieldParagraph + closing;
  }).join("");

  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${RELATIONSHIPS}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">` +
      `<Relationship Id="rId7" Type="${RELATIONSHIPS}/header" Target="header1.xml"/>` +
      `<Relationship Id="rId8" Type="${RELATIONSHIPS}/footer" Target="footer1.xml"/>` +
      `<Relationship Id="rId9" Type="${RELATIONSHIPS}/footnotes" Target="footnotes.xml"/>` +
      `<Relationship Id="rId10" Type="${RELATIONSHIPS}/endnotes" Target="endnotes.xml"/>` +
      `<Relationship Id="rId11" Type="${RELATIONSHIPS}/styles" Target="styles.xml"/>` +
      `</Relationships>`,
  );
  zip.set(
    "word/styles.xml",
    `<w:styles xmlns:w="${WORDPROCESSING}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>`,
  );
  zip.set(
    "word/header1.xml",
    `<w:hdr xmlns:w="${WORDPROCESSING}">${paragraph(inStory("header"))}</w:hdr>`,
  );
  zip.set(
    "word/footer1.xml",
    `<w:ftr xmlns:w="${WORDPROCESSING}">${paragraph(inStory("footer"))}</w:ftr>`,
  );
  const separators = (kind: "footnote" | "endnote"): string =>
    `<w:${kind} w:type="separator" w:id="-1">${paragraph("<w:r><w:separator/></w:r>")}</w:${kind}>` +
    `<w:${kind} w:type="continuationSeparator" w:id="0">${paragraph("<w:r><w:continuationSeparator/></w:r>")}</w:${kind}>`;
  zip.set(
    "word/footnotes.xml",
    `<w:footnotes xmlns:w="${WORDPROCESSING}">${separators("footnote")}` +
      `<w:footnote w:id="1">${paragraph(`<w:r><w:footnoteRef/></w:r>${text(" ")}${inStory("footnote")}`)}</w:footnote>` +
      `</w:footnotes>`,
  );
  zip.set(
    "word/endnotes.xml",
    `<w:endnotes xmlns:w="${WORDPROCESSING}">${separators("endnote")}` +
      `<w:endnote w:id="1">${paragraph(`<w:r><w:endnoteRef/></w:r>${text(" ")}${inStory("endnote")}`)}</w:endnote>` +
      `</w:endnotes>`,
  );
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${WORDPROCESSING}" xmlns:r="${RELATIONSHIPS}"><w:body>${body}` +
      `<w:sectPr><w:headerReference w:type="default" r:id="rId7"/><w:footerReference w:type="default" r:id="rId8"/></w:sectPr>` +
      `</w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

/** The one field run's measured text, read off the line that holds it. */
const measuredField = (
  stories: readonly (readonly [FlowBlock, Measure])[],
): MeasuredFieldText => {
  const found = stories.flatMap(([block, measure]) => {
    if (block.kind !== "paragraph" || measure.kind !== "paragraph") {
      return [];
    }
    const runIndex = block.runs.findIndex((run) => run.kind === "field");
    if (runIndex === -1) {
      return [];
    }
    const line = measure.lines.find(
      ({ fromRun, toRun }) => fromRun <= runIndex && runIndex <= toRun,
    );
    return [line?.fieldText?.get(runIndex)];
  });
  expect(found).toHaveLength(1);
  const [measured] = found;
  if (measured === undefined) {
    return expect.unreachable("the field's line carries no measured text");
  }
  return measured;
};

const glyphRunsOf = (
  primitives: readonly DisplayPrimitive[],
): DisplayGlyphRun[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return [primitive];
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        return glyphRunsOf(primitive.children);
      default:
        return [];
    }
  });

const MARKED = new RegExp(`${OPEN_MARK}(.*?)${CLOSE_MARK}`, "gu");
const markedTexts = (pageText: string): string[] =>
  [...pageText.matchAll(MARKED)].map((match) => match[1] ?? "");

/** Per page, what a painter draws between the marker words. */
type PaintedField = { readonly page: Page; readonly painted: string };

const paintedByDisplayList = (
  layout: Layout,
  build: () => ReturnType<typeof buildDisplayList>,
): PaintedField[] =>
  build().pages.flatMap((displayPage, index) => {
    const page = layout.pages[index];
    if (page === undefined) {
      return expect.unreachable("the display list has a page the layout lacks");
    }
    const pageText = glyphRunsOf(displayPage.primitives)
      .map((run) => run.text)
      .join("")
      .replace(/\s+/gu, "");
    return markedTexts(pageText).map((painted) => ({ page, painted }));
  });

const textOf = (element: FakeElement): string =>
  element.textContent?.replace(/\s+/gu, "") ?? "";

/**
 * Per page, what the editor's page painter draws between the marker words:
 * the page with its header and footer, and its footnote area.
 */
const paintedByPagePainter = (
  layout: Layout,
  furniture: HeadlessLayoutResult["furniture"],
  blockLookup: HeadlessLayoutResult["blockLookup"],
): PaintedField[] => {
  const sectionPageCounts = buildSectionPageCounts(layout.pages);
  // SAFETY: the fake implements every DOM member the painter calls.
  const document = fakeDocument as unknown as Document;
  return layout.pages.flatMap((page) => {
    const sectionPages = sectionPageCounts.get(page.sectionIndex ?? 0);
    const context: RenderContext = {
      pageNumber: page.logicalNumber,
      ...(page.logicalNumberFormat === undefined
        ? {}
        : { pageNumberFormat: page.logicalNumberFormat }),
      totalPages: layout.pages.length,
      section: "body",
      ...(sectionPages === undefined ? {} : { sectionPages }),
      ...(furniture.runningStyleReferences === undefined
        ? {}
        : {
            runningStyle: {
              page: page.number,
              references: furniture.runningStyleReferences,
            },
          }),
    };
    const refs = page.headerFooterRefs;
    const headerContent =
      refs?.headerDefault === undefined
        ? undefined
        : furniture.headerContentByRId?.get(refs.headerDefault);
    const footerContent =
      refs?.footerDefault === undefined
        ? undefined
        : furniture.footerContentByRId?.get(refs.footerDefault);
    const pageElement = renderPage(page, context, {
      blockLookup,
      document,
      ...(headerContent === undefined ? {} : { headerContent }),
      ...(footerContent === undefined ? {} : { footerContent }),
    });
    const footnotes: FootnoteRenderItem[] = (page.footnoteIds ?? []).flatMap(
      (noteId) => {
        const content = furniture.footnoteContentById?.get(noteId);
        return content === undefined
          ? []
          : [{ noteId, displayNumber: String(content.displayNumber), content }];
      },
    );
    const footnoteArea = renderFootnoteArea(
      footnotes,
      page.size.w - page.margins.left - page.margins.right,
      document,
      context,
    );
    // SAFETY: the painter built both elements with the fake document.
    const pageText = [pageElement, footnoteArea]
      .map((element) => textOf(element as unknown as FakeElement))
      .join("");
    return markedTexts(pageText).map((painted) => ({ page, painted }));
  });
};

const expectedOn = (
  measured: MeasuredFieldText,
  instruction: string,
  page: Page,
  pages: readonly Page[],
): string => {
  switch (measured.type) {
    case "fixed":
      return measured.text;
    case "perPage": {
      const oracle = pageOracleFor(instruction);
      if (oracle === undefined) {
        return expect.unreachable(`${instruction} is not a page field`);
      }
      return oracle(page, pages);
    }
  }
};

/** Where each story's field is drawn: every page, or one. */
const expectedCount = (story: Story, pages: number): number =>
  story === "header" || story === "footer" ? pages : 1;

const fieldCaseArbitrary: fc.Arbitrary<FieldCase> = fc
  .integer({ min: 1, max: 3 })
  .chain((bodyPages) =>
    fc.record({
      story: fc.constantFrom(...STORIES),
      instruction: fc.constantFrom(...INSTRUCTIONS),
      cached: fc.constantFrom("", "1", "cached"),
      locked: fc.boolean(),
      bodyPages: fc.constant(bodyPages),
      fieldPage: fc.nat({ max: bodyPages - 1 }),
    }),
  );

describe("a field paints the text its layout measured", () => {
  test(
    "in every story, on the display list and the page painter",
    async () => {
      installHeadlessMeasureProvider({ load: () => [] });
      await assertProperty(
        fc.asyncProperty(fieldCaseArbitrary, async (field) => {
          const laidOut = await layoutDocxHeadless(
            await packageWithField(field),
            { pageGap: 0, clock: DEFAULT_FIELD_CLOCK },
          );
          if (laidOut.isErr()) {
            throw laidOut.error;
          }
          const {
            layout,
            blockLookup,
            documentFeatures,
            furniture,
            embeddedFonts,
          } = laidOut.value;
          const measured = measuredField([
            ...[...blockLookup.values()].map(
              ({ block, measure }) => [block, measure] as const,
            ),
            ...[
              ...(furniture.headerContentByRId?.values() ?? []),
              ...(furniture.footerContentByRId?.values() ?? []),
              ...(furniture.footnoteContentById?.values() ?? []),
            ].flatMap(({ blocks, measures }) =>
              blocks.flatMap((block, index) => {
                const measure = measures[index];
                return measure === undefined ? [] : [[block, measure] as const];
              }),
            ),
          ]);
          if (field.locked) {
            expect(measured).toEqual({ type: "fixed", text: field.cached });
          }

          const fromList = paintedByDisplayList(layout, () =>
            buildDisplayList({
              layout,
              blockLookup,
              documentFeatures,
              ...furniture,
              embeddedFonts,
            }),
          );

          const fromPainter = paintedByPagePainter(
            layout,
            furniture,
            blockLookup,
          );

          for (const painted of [fromList, fromPainter]) {
            expect(painted).toHaveLength(
              expectedCount(field.story, layout.pages.length),
            );
            for (const { page, painted: drawn } of painted) {
              expect({ story: field.story, drawn }).toEqual({
                story: field.story,
                drawn: expectedOn(
                  measured,
                  field.instruction,
                  page,
                  layout.pages,
                ).replace(/\s+/gu, ""),
              });
              if (field.story === "body" && measured.type === "perPage") {
                expect(drawn).toBe(measured.measureText);
              }
            }
          }
        }),
        { id: "fields/painted-field-text-is-measured", numRuns: 80 },
      );
    },
    propertyTestTimeout(120_000),
  );
});
