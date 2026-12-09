import {
  afterEach,
  beforeEach,
  describe,
  expect,
  setDefaultTimeout,
  test,
} from "bun:test";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";

import { ZipArchive } from "@stll/docx-core/zip";
import {
  FolioDocxReviewer,
  type FolioDocxReviewerOptions,
} from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import { makeTempDir } from "./__tests__/fixtures";
import { makePng } from "./__tests__/images";
import { captureIo, dataOf } from "./__tests__/io";
import {
  buildPackage,
  type PackageFixture,
  packageTexts,
} from "./__tests__/package-fixtures";
import { runFolioCli } from "./cli";
import { type MeasuredFont, measureText } from "./cli-fonts";
import { runPackageRewrite } from "./package-rewrite";

setDefaultTimeout(DISK_SYNC_TEST_TIMEOUT_MS);

const p = (id: string, text: string, properties = ""): string =>
  `<w:p w14:paraId="${id}" w14:textId="77777777">${properties === "" ? "" : `<w:pPr>${properties}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const style = (id: string): string => `<w:pStyle w:val="${id}"/>`;
const paragraphStyle = (id: string, extra = ""): string =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/>${extra}</w:style>`;

/** A filing template: front matter, an old body with a section break, and a signature block. */
const TEMPLATE: PackageFixture = {
  body:
    p("10000001", "IN THE MATTER OF {{party}}", style("Title")) +
    p("10000002", "Counsel: Old Firm") +
    p("10000003", "Old heading", style("Heading1")) +
    p(
      "10000004",
      "Old body text.",
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
    ) +
    p("10000005", "More old text.") +
    p("10000006", "Signed: ____________"),
  sectPr:
    '<w:sectPr><w:headerReference w:type="first" r:id="rIdFirst"/><w:footerReference w:type="default" r:id="rIdFooter"/>' +
    '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:titlePg/></w:sectPr>',
  headers: { rIdFirst: p("20000001", "Matter {{matter}}") },
  footers: { rIdFooter: p("30000001", "Footer stays") },
  styles:
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    paragraphStyle("Title") +
    paragraphStyle("Heading1", '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>') +
    paragraphStyle("HeadingA", '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>') +
    paragraphStyle("HeadingB", '<w:pPr><w:outlineLvl w:val="1"/></w:pPr>') +
    paragraphStyle("BodyNumbered") +
    paragraphStyle("Quote") +
    paragraphStyle("ListPara") +
    '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/></w:style>',
  numbering:
    '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>' +
    '<w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/></w:lvl></w:abstractNum>' +
    '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
    '<w:num w:numId="28"><w:abstractNumId w:val="1"/></w:num>' +
    '<w:num w:numId="5"><w:abstractNumId w:val="2"/></w:num>',
};

const STYLES = {
  h2: "HeadingA",
  h3: "HeadingB",
  numberedParagraph: { style: "BodyNumbered", numId: 5 },
  quote: "Quote",
  list: { style: "ListPara", numId: 28 },
  table: "TableGrid",
};

const MARKDOWN = [
  "## Facts",
  "",
  "The **claimant** relies on *two* points.",
  "",
  "1. First point.",
  "2. Second point.",
  "",
  "- A bullet",
  "  - A nested bullet",
  "",
  "> A quoted passage.",
  "",
  "| Exhibit | Page |",
  "| --- | --- |",
  "| A | 3 |",
  "",
  "### Relief",
  "",
  "The claimant asks for costs.",
].join("\n");

const fill = async (
  args: Record<string, unknown>,
  session?: FolioDocxReviewerOptions["session"],
) => {
  const outcome = (
    await runPackageRewrite("fillTemplate", await buildPackage(TEMPLATE), args)
  ).unwrap();
  const bytes = await outcome.bytes();
  if (bytes === null) throw new Error("expected a document");
  return {
    report: outcome.report,
    bytes,
    reviewer: await FolioDocxReviewer.fromBuffer(
      bytes.slice().buffer,
      session === undefined ? {} : { session },
    ),
  };
};

const paragraphs = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.flatMap((block) =>
    block.kind === "diagnostic"
      ? []
      : [
          {
            text: block.text,
            ...(block.styleId !== undefined && { style: block.styleId }),
            ...(block.listReference !== undefined && {
              list: block.listReference,
            }),
          },
        ],
  );

describe("fill_template", () => {
  test("keeps the front matter and the signature, styles Markdown content through the map, and fills fields", async () => {
    const { report, bytes, reviewer } = await fill({
      markdown: MARKDOWN,
      styles: STYLES,
      keepFrom: "Signed:",
      fields: { party: "Acme Ltd", matter: "M-17" },
      replaceText: { "Old Firm": "New Chambers" },
    });
    expect(report).toEqual({
      kept: { front: 2, tail: 1 },
      removed: 3,
      inserted: 10,
      fields: { party: 1, matter: 1, "Old Firm": 1 },
      warnings: ["1 section break in the replaced body went with it."],
    });
    expect(paragraphs(reviewer)).toEqual([
      { text: "IN THE MATTER OF Acme Ltd", style: "Title" },
      { text: "Counsel: New Chambers" },
      { text: "Facts", style: "HeadingA" },
      { text: "The claimant relies on two points." },
      {
        text: "First point.",
        style: "BodyNumbered",
        list: { numId: 5, level: 0 },
      },
      {
        text: "Second point.",
        style: "BodyNumbered",
        list: { numId: 5, level: 0 },
      },
      { text: "A bullet", style: "ListPara", list: { numId: 28, level: 0 } },
      {
        text: "A nested bullet",
        style: "ListPara",
        list: { numId: 28, level: 1 },
      },
      { text: "A quoted passage.", style: "Quote" },
      { text: "Exhibit" },
      { text: "Page" },
      { text: "A" },
      { text: "3" },
      { text: "Relief", style: "HeadingB" },
      { text: "The claimant asks for costs." },
      { text: "Signed: ____________" },
    ]);
    const texts = await packageTexts(bytes);
    const document = texts.get("word/document.xml") ?? "";
    expect(document).toMatch(
      /<w:b\/><\/w:rPr><w:t xml:space="preserve">claimant/u,
    );
    expect(document).toMatch(/<w:i\/><\/w:rPr><w:t xml:space="preserve">two/u);
    expect(document).toContain('<w:tblStyle w:val="TableGrid"/>');
    expect(document).toContain("<w:tblHeader/>");
    expect(document).not.toContain("Old body text.");
    // The final section, its first-page header and footer stay.
    expect(document).toContain("<w:titlePg/>");
    expect(texts.get("word/header-rIdFirst.xml")).toContain("Matter M-17");
    expect(texts.get("word/footer-rIdFooter.xml")).toContain("Footer stays");
  });

  test.each(["canonical"] as const)(
    "%s reads a block list that keeps the front matter through keepUntil",
    async (session) => {
      const { report, reviewer } = await fill(
        {
          blocks: [
            { type: "heading", level: 2, text: "Grounds" },
            {
              type: "numberedParagraph",
              runs: ["The ", { text: "first", bold: true }, " ground."],
            },
            { type: "paragraph", text: "Plain.", style: "Quote" },
            { type: "table", rows: [["a", "b"]] },
          ],
          styles: STYLES,
          keepUntil: "10000003",
        },
        session,
      );
      expect(report).toMatchObject({
        kept: { front: 3, tail: 0 },
        removed: 3,
        inserted: 4,
      });
      expect(paragraphs(reviewer).map(({ text }) => text)).toEqual([
        "IN THE MATTER OF {{party}}",
        "Counsel: Old Firm",
        "Old heading",
        "Grounds",
        "The first ground.",
        "Plain.",
        "a",
        "b",
        ...(session === "canonical" ? [""] : []),
      ]);
    },
  );

  test("refuses content it cannot place", async () => {
    const template = await buildPackage(TEMPLATE);
    for (const [args, code] of [
      [{}, "invalid_input"],
      [{ markdown: "x", blocks: [] }, "invalid_input"],
      [{ markdown: "x", styles: { h2: "Missing" } }, "invalid_input"],
      [{ markdown: "x", styles: { list: { numId: 99 } } }, "invalid_input"],
      [{ markdown: "x", styles: { heading: "HeadingA" } }, "invalid_input"],
      [{ markdown: "x", keepUntil: "No such text" }, "not_found"],
      [{ blocks: [{ type: "image" }] }, "invalid_input"],
      [
        { blocks: [{ type: "image", path: "a.png", width: 0 }] },
        "invalid_input",
      ],
      [{ blocks: [{ type: "video", path: "a.mp4" }] }, "invalid_input"],
    ] as const) {
      const outcome = await runPackageRewrite("fillTemplate", template, args);
      expect(outcome.isErr() && outcome.error.code).toBe(code);
    }
    const headless = await buildPackage({
      ...TEMPLATE,
      body: p("10000001", "Only text"),
    });
    const outcome = await runPackageRewrite("fillTemplate", headless, {
      markdown: "x",
    });
    expect(outcome.isErr() && outcome.error.code).toBe("invalid_input");
    // The hint shows how the body opens, to name the last block to keep.
    expect(outcome.isErr() && outcome.error.hint).toContain(
      '--keep-until "Only text". The body opens with [10000001] "Only text".',
    );
  });
});

/** A wide register: short label columns beside long prose columns. */
const WIDE_TABLE = [
  "## Register",
  "",
  "Body text before the table.",
  "",
  "| No | Date | Ref | Party | Description | Status | Amount | Notes | Code | Page | Type | Comment |",
  "| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |",
  "| 1 | 2024 | A-1 | Seller | The seller delivers the goods to the buyer's warehouse within thirty days of the order and bears the risk until delivery | Open | 100 | Payment falls due within fourteen days after the invoice reaches the buyer | X1 | 3 | Sale | The parties may extend the period by written agreement before it lapses |",
  "| 2 | 2025 | B-2 | Buyer | The buyer inspects the goods on arrival and reports any defect in writing without undue delay | Closed | 250 | Defects found later are reported within the warranty period stated in the annex | Y2 | 7 | Lease | No further claims arise once the final instalment has been paid in full |",
].join("\n");

/** The face cell text sets in when no style names one. */
const TIMES: MeasuredFont = {
  family: "Times New Roman",
  halfPoints: 22,
  bold: false,
  italic: false,
};

const tableXml = (document: string): string =>
  /<w:tbl>.*<\/w:tbl>/su.exec(document)?.[0] ?? "";

const gridWidths = (table: string): number[] =>
  [...table.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((match) =>
    Number(match[1]),
  );

const LAYOUT_TEMPLATE = (pageSize: string): PackageFixture => ({
  ...TEMPLATE,
  sectPr:
    `<w:sectPr>${pageSize}<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" ` +
    `w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`,
  styles:
    (TEMPLATE.styles ?? "") +
    paragraphStyle(
      "BodyIndented",
      '<w:pPr><w:ind w:left="1134"/><w:jc w:val="both"/></w:pPr>',
    ) +
    paragraphStyle("TableText") +
    '<w:style w:type="table" w:styleId="Centred"><w:name w:val="Centred"/>' +
    '<w:pPr><w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr></w:style>',
});

const fillLayout = async (
  template: PackageFixture,
  args: Record<string, unknown>,
): Promise<string> => {
  const outcome = (
    await runPackageRewrite("fillTemplate", await buildPackage(template), args)
  ).unwrap();
  const bytes = await outcome.bytes();
  if (bytes === null) throw new Error("expected a document");
  return (await packageTexts(bytes)).get("word/document.xml") ?? "";
};

describe("fill_template tables", () => {
  test.each([
    ["portrait", '<w:pgSz w:w="11906" w:h="16838"/>', 9026, false],
    [
      "landscape",
      '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>',
      13_958,
      true,
    ],
  ] as const)(
    "a %s table spans the text width with columns sized to their content",
    async (_, pageSize, textWidth, wordsFit) => {
      const document = await fillLayout(LAYOUT_TEMPLATE(pageSize), {
        markdown: WIDE_TABLE,
        styles: { ...STYLES, paragraph: "BodyIndented" },
        keepFrom: "Signed:",
      });
      const table = tableXml(document);
      expect(table).toContain('<w:tblW w:w="5000" w:type="pct"/>');
      const widths = gridWidths(table);
      expect(widths).toHaveLength(12);
      expect(widths.reduce((sum, width) => sum + width, 0)).toBe(textWidth);
      const [no, date, , , description, status, , notes, , , , comment] =
        widths;
      if (wordsFit) {
        // Each label column fits its longest word; prose columns take the rest.
        expect(no).toBeGreaterThanOrEqual(measureText("No", TIMES) + 216);
        expect(status).toBeGreaterThanOrEqual(
          measureText("Closed", TIMES) + 216,
        );
        for (const prose of [description, notes, comment])
          expect(prose).toBeGreaterThan(2 * (date ?? 0));
      } else {
        // Too many words for the page: every column gives up the same share.
        expect(no).toBeLessThan(date ?? 0);
        for (const prose of [description, notes, comment])
          expect(prose).toBeGreaterThan(date ?? 0);
      }
      // Every cell states its column's width.
      const cellWidths = [
        ...table.matchAll(/<w:tcW w:w="(\d+)" w:type="dxa"\/>/gu),
      ].map((match) => Number(match[1]));
      expect(cellWidths).toEqual([...widths, ...widths, ...widths]);
      // Cell text is left aligned without the body indent; body text keeps its style.
      expect(table).not.toContain("BodyIndented");
      expect(table.match(/<w:p[ >]/gu)).toHaveLength(36);
      expect(
        table.match(
          /<w:pPr><w:ind w:left="0" w:right="0" w:firstLine="0"\/><w:jc w:val="left"\/><\/w:pPr>/gu,
        ),
      ).toHaveLength(36);
      expect(document).toMatch(
        /<w:pStyle w:val="BodyIndented"\/><\/w:pPr><w:r><w:t xml:space="preserve">Body text before/u,
      );
    },
  );

  test("delimiter dashes that differ give relative column widths", async () => {
    const document = await fillLayout(
      LAYOUT_TEMPLATE('<w:pgSz w:w="11906" w:h="16838"/>'),
      {
        markdown: [
          "## Terms",
          "",
          "```",
          "| not | a | table |",
          "|-|--------|-|",
          "```",
          "",
          "| Term | Meaning | Note |",
          "|---|------------|---|",
          "| A | B | C |",
        ].join("\n"),
        styles: STYLES,
        keepFrom: "Signed:",
      },
    );
    const [term, meaning, note] = gridWidths(tableXml(document));
    expect((meaning ?? 0) / (term ?? 1)).toBeCloseTo(4, 1);
    expect(note).toBe(term);
  });

  test("cell text takes the table text style, or else the table style's own look", async () => {
    const template = LAYOUT_TEMPLATE('<w:pgSz w:w="11906" w:h="16838"/>');
    const markdown = "## Terms\n\n| A | B |\n| --- | --- |\n| 1 | 2 |";
    const mapped = tableXml(
      await fillLayout(template, {
        markdown,
        styles: {
          ...STYLES,
          paragraph: "BodyIndented",
          tableText: "TableText",
        },
        keepFrom: "Signed:",
      }),
    );
    expect(
      mapped.match(/<w:pPr><w:pStyle w:val="TableText"\/><\/w:pPr>/gu),
    ).toHaveLength(4);
    const own = tableXml(
      await fillLayout(template, {
        markdown,
        styles: { ...STYLES, table: "Centred" },
        keepFrom: "Signed:",
      }),
    );
    expect(
      own.match(
        /<w:pPr><w:spacing w:after="0"\/><w:ind w:left="0" w:right="0" w:firstLine="0"\/><w:jc w:val="center"\/><\/w:pPr>/gu,
      ),
    ).toHaveLength(4);
    const refused = await runPackageRewrite(
      "fillTemplate",
      await buildPackage(template),
      { markdown, styles: { tableText: "Missing" } },
    );
    expect(refused.isErr() && refused.error.code).toBe("invalid_input");
  });

  test("a header row turns on the table style's first row look", async () => {
    const template = LAYOUT_TEMPLATE('<w:pgSz w:w="11906" w:h="16838"/>');
    const headed = tableXml(
      await fillLayout(template, {
        markdown: "## Terms\n\n| A | B |\n| --- | --- |\n| 1 | 2 |",
        styles: STYLES,
        keepFrom: "Signed:",
      }),
    );
    expect(headed).toMatch(
      /<w:tblPr><w:tblStyle w:val="TableGrid"\/><w:tblW w:w="5000" w:type="pct"\/><w:tblLayout w:type="fixed"\/><w:tblLook w:val="0420" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"\/><\/w:tblPr>/u,
    );
    const plain = tableXml(
      await fillLayout(template, {
        blocks: [
          { type: "heading", level: 2, text: "Terms" },
          { type: "table", rows: [["a", "b"]] },
        ],
        keepFrom: "Signed:",
      }),
    );
    // Unstyled tables keep their borders ahead of the look.
    expect(plain).toMatch(
      /<\/w:tblBorders><w:tblLayout w:type="fixed"\/><w:tblLook w:val="0400" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"\/><\/w:tblPr>/u,
    );
  });

  test("a table matches the look of a kept template table, or else its style's", async () => {
    const markdown = "## Terms\n\n| A | B |\n| --- | --- |\n| 1 | 2 |";
    const base = LAYOUT_TEMPLATE('<w:pgSz w:w="11906" w:h="16838"/>');
    const keptTable =
      '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblLook w:val="01E0"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>' +
      p("40000001", "Kept") +
      "</w:tc></w:tr></w:tbl>";
    const kept = await fillLayout(
      { ...base, body: `${base.body ?? ""}${keptTable}` },
      { markdown, styles: STYLES, keepFrom: "Signed:" },
    );
    // The new table comes first; it takes the kept table's last row and
    // column flags from the bitmask.
    expect(tableXml(kept)).toContain(
      '<w:tblLook w:val="01E0" w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="1" w:noHBand="0" w:noVBand="0"/>',
    );
    const styled = await fillLayout(
      {
        ...base,
        styles:
          (base.styles ?? "") +
          '<w:style w:type="table" w:styleId="Banded"><w:name w:val="Banded"/>' +
          '<w:tblPr><w:tblLook w:firstColumn="1" w:noHBand="1"/></w:tblPr></w:style>' +
          '<w:style w:type="table" w:styleId="BandedChild"><w:name w:val="BandedChild"/>' +
          '<w:basedOn w:val="Banded"/></w:style>',
      },
      {
        markdown,
        styles: { ...STYLES, table: "BandedChild" },
        keepFrom: "Signed:",
      },
    );
    expect(tableXml(styled)).toContain(
      '<w:tblLook w:val="02A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="1" w:noVBand="0"/>',
    );
  });

  test("a block list table takes stated relative widths", async () => {
    const document = await fillLayout(
      LAYOUT_TEMPLATE('<w:pgSz w:w="11906" w:h="16838"/>'),
      {
        blocks: [
          { type: "heading", level: 2, text: "Terms" },
          { type: "table", rows: [["a", "b"]], widths: [1, 3] },
        ],
        styles: STYLES,
        keepFrom: "Signed:",
      },
    );
    expect(gridWidths(tableXml(document))).toEqual([2256, 6770]);
  });
});

/** A landscape template whose table style sets 8 pt Arial with a bold header row. */
const REGISTER_TEMPLATE = (
  pageSize: string,
  tableStyleExtra = "",
): PackageFixture => {
  const base = LAYOUT_TEMPLATE(pageSize);
  return {
    ...base,
    styles:
      (base.styles ?? "") +
      '<w:style w:type="table" w:styleId="Register"><w:name w:val="Register"/>' +
      '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="16"/></w:rPr>' +
      tableStyleExtra +
      '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:caps/></w:rPr></w:tblStylePr></w:style>',
  };
};

const LANDSCAPE = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>';
const PORTRAIT = '<w:pgSz w:w="11906" w:h="16838"/>';

const ARIAL_8: MeasuredFont = {
  family: "Arial",
  halfPoints: 16,
  bold: false,
  italic: false,
};

type CellCheck = { word: string; width: number; room: number };

/**
 * Every word of a written table against its column: the column's grid width
 * less the left and right cell margins the table states (the default 108 when it
 * states none), with each word measured in `font`, bold where its run or the
 * header row is bold, capitalised in the header row.
 */
const wordsAgainstColumns = (
  table: string,
  font: MeasuredFont,
): CellCheck[] => {
  const widths = gridWidths(table);
  const margins = /<w:tblCellMar>(.*?)<\/w:tblCellMar>/su.exec(table)?.[1];
  const side = (name: string) =>
    Number(
      new RegExp(`<w:${name} w:w="(\\d+)" w:type="dxa"/>`, "u").exec(
        margins ?? "",
      )?.[1] ?? 108,
    );
  const padding = side("left") + side("right");
  const checks: CellCheck[] = [];
  for (const [row, rowXml] of [
    ...table.matchAll(/<w:tr>(.*?)<\/w:tr>/gsu),
  ].entries()) {
    const header = row === 0 && rowXml[1]?.includes("<w:tblHeader/>") === true;
    for (const [column, cellXml] of [
      ...(rowXml[1] ?? "").matchAll(/<w:tc>(.*?)<\/w:tc>/gsu),
    ].entries()) {
      for (const run of (cellXml[1] ?? "").matchAll(
        /<w:r>(<w:rPr>.*?<\/w:rPr>)?<w:t xml:space="preserve">([^<]*)<\/w:t><\/w:r>/gsu,
      )) {
        const bold = header || (run[1]?.includes("<w:b/>") ?? false);
        for (const word of (run[2] ?? "").split(/\s+/u)) {
          if (word === "") continue;
          const text = header ? word.toUpperCase() : word;
          checks.push({
            word,
            width: measureText(text, { ...font, bold }),
            room: (widths[column] ?? 0) - padding,
          });
        }
      }
    }
  }
  return checks;
};

const fillReport = async (
  template: PackageFixture,
  args: Record<string, unknown>,
) => {
  const outcome = (
    await runPackageRewrite("fillTemplate", await buildPackage(template), args)
  ).unwrap();
  const bytes = await outcome.bytes();
  if (bytes === null) throw new Error("expected a document");
  return {
    table: tableXml((await packageTexts(bytes)).get("word/document.xml") ?? ""),
    // The template's old body takes a section break with it; only table warnings count here.
    warnings: (outcome.report as { warnings: string[] }).warnings.filter(
      (warning) => warning.startsWith("Table"),
    ),
  };
};

/** A twelve-column register: short label columns holding long words, bold capitals and Czech text. */
const REGISTER = [
  "## Register",
  "",
  "| Č. | Typ | Stav | Strana | Popis | Částka | Lhůta | Kód | Pozn. | Příloha | Druh | Komentář |",
  "| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |",
  "| 1 | **AMENDMENT** | Vyjednatelná | Prodávající | Prodávající dodá zboží do skladu kupujícího do třiceti dnů | 1 250 000 | 14 | **NEPŘEVODITELNÝ** | Ano | Příloha č. 3 | Smlouva | Strany mohou lhůtu prodloužit písemnou dohodou |",
  "| 2 | **ZMĚNA** | Nevyjednatelná | Kupující | Kupující zboží prohlédne a vady oznámí bez zbytečného odkladu | 980 000 | 30 | **SUPPLEMENTARY** | Ne | Příloha č. 12 | Dodatek | Po zaplacení poslední splátky nevznikají další nároky |",
].join("\n");

describe("fill_template table fit", () => {
  test("every word fits its column, measured in the table style's font", async () => {
    const { table, warnings } = await fillReport(REGISTER_TEMPLATE(LANDSCAPE), {
      markdown: REGISTER,
      styles: { ...STYLES, table: "Register" },
      keepFrom: "Signed:",
    });
    const checks = wordsAgainstColumns(table, ARIAL_8);
    expect(checks.length).toBeGreaterThan(60);
    expect(checks.filter(({ width, room }) => width > room)).toEqual([]);
    expect(warnings).toEqual([]);
    // Fixed layout keeps the widths; the properties stay in schema order.
    expect(table).toMatch(
      /<w:tblPr><w:tblStyle w:val="Register"\/><w:tblW w:w="5000" w:type="pct"\/><w:tblLayout w:type="fixed"\/>(<w:tblCellMar>.*?<\/w:tblCellMar>)?<w:tblLook [^>]*\/><\/w:tblPr>/u,
    );
    // Short rows stay on one page; the header row keeps repeating.
    expect(
      table.match(/<w:trPr><w:cantSplit\/><w:tblHeader\/><\/w:trPr>/gu),
    ).toHaveLength(1);
    expect(table.match(/<w:trPr><w:cantSplit\/><\/w:trPr>/gu)).toHaveLength(2);
  });

  test("cell margins narrow before a word has to break", async () => {
    // Eight such words need more than the portrait width with the default 108 twip
    // margins, and less with 57 twip ones.
    const word = measureText("Vyjednatelná", ARIAL_8);
    expect(8 * (word + 216)).toBeGreaterThan(9026);
    expect(8 * (word + 114)).toBeLessThan(9026);
    const row = Array.from({ length: 8 }, () => "Vyjednatelná");
    const { table, warnings } = await fillReport(REGISTER_TEMPLATE(PORTRAIT), {
      blocks: [
        { type: "heading", level: 2, text: "Register" },
        { type: "table", rows: [row, row] },
      ],
      styles: { ...STYLES, table: "Register" },
      keepFrom: "Signed:",
    });
    const margin = Number(
      /<w:tblCellMar><w:left w:w="(\d+)" w:type="dxa"\/><w:right w:w="\1" w:type="dxa"\/><\/w:tblCellMar>/u.exec(
        table,
      )?.[1],
    );
    expect(margin).toBeGreaterThanOrEqual(57);
    expect(margin).toBeLessThan(108);
    expect(table).toMatch(
      /<w:tblLayout w:type="fixed"\/><w:tblCellMar>.*?<\/w:tblCellMar><w:tblLook /u,
    );
    const checks = wordsAgainstColumns(table, ARIAL_8);
    expect(checks.filter(({ width, room }) => width > room)).toEqual([]);
    expect(warnings).toEqual([]);
  });

  test("a table whose words cannot fit says so", async () => {
    const words = Array.from({ length: 16 }, () => "Nepřevoditelnost");
    const { table, warnings } = await fillReport(REGISTER_TEMPLATE(PORTRAIT), {
      blocks: [
        { type: "heading", level: 2, text: "Register" },
        { type: "table", rows: [words, words] },
      ],
      styles: { ...STYLES, table: "Register" },
      keepFrom: "Signed:",
    });
    expect(gridWidths(table).reduce((sum, width) => sum + width, 0)).toBe(9026);
    expect(table).toContain('<w:left w:w="57" w:type="dxa"/>');
    expect(warnings).toEqual([
      expect.stringContaining(
        "Table 1 has 16 columns whose longest words need more than the text width",
      ),
    ]);
  });

  test("a table style's own cell margins are the ones measured against", async () => {
    const { table } = await fillReport(
      REGISTER_TEMPLATE(
        LANDSCAPE,
        '<w:tblPr><w:tblCellMar><w:left w:w="200" w:type="dxa"/><w:right w:w="200" w:type="dxa"/></w:tblCellMar></w:tblPr>',
      ),
      {
        blocks: [
          { type: "heading", level: 2, text: "Register" },
          { type: "table", rows: [["Vyjednatelná", "a"]], widths: [1, 50] },
        ],
        styles: { ...STYLES, table: "Register" },
        keepFrom: "Signed:",
      },
    );
    const [label] = gridWidths(table);
    expect(label).toBeGreaterThanOrEqual(
      measureText("Vyjednatelná", ARIAL_8) + 400,
    );
    expect(table).not.toContain("<w:tblCellMar>");
  });

  test("a row taller than a third of the page may still break across pages", async () => {
    const long = Array.from(
      { length: 900 },
      (_, i) => `slovo${String(i)}`,
    ).join(" ");
    const { table } = await fillReport(REGISTER_TEMPLATE(PORTRAIT), {
      blocks: [
        { type: "heading", level: 2, text: "Register" },
        {
          type: "table",
          rows: [
            ["Krátký", "řádek"],
            ["Dlouhý", long],
          ],
          header: true,
        },
      ],
      styles: { ...STYLES, table: "Register" },
      keepFrom: "Signed:",
    });
    const rows = [...table.matchAll(/<w:tr>(.*?)<\/w:tr>/gsu)].map(
      (match) => match[1] ?? "",
    );
    expect(rows).toHaveLength(2);
    expect(rows[0]).toContain("<w:cantSplit/>");
    expect(rows[1]).not.toContain("<w:cantSplit/>");
  });
});

/** A template whose fill-me markers are highlighted or shaded runs. */
const MARKED_TEMPLATE: PackageFixture = {
  body:
    '<w:p><w:r><w:rPr><w:b/><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve">Dated [●] December 2026</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t xml:space="preserve">For </w:t></w:r><w:r><w:rPr><w:i/><w:shd w:val="clear" w:color="auto" w:fill="ffff00"/></w:rPr><w:t>{{party}}</w:t></w:r></w:p>' +
    '<w:p><w:r><w:rPr><w:color w:val="FFFFFF"/><w:shd w:val="clear" w:color="auto" w:fill="000080"/></w:rPr><w:t>{{ref}}</w:t></w:r></w:p>' +
    '<w:p><w:r><w:rPr><w:highlight w:val="green"/></w:rPr><w:t>Drafting note</w:t></w:r></w:p>' +
    p("10000003", "Old heading", style("Heading1")),
  styles:
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    paragraphStyle("Heading1", '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>'),
};

const fillMarked = async (args: Record<string, unknown>) => {
  const outcome = (
    await runPackageRewrite(
      "fillTemplate",
      await buildPackage(MARKED_TEMPLATE),
      {
        markdown: "Body text.",
        fields: { party: "Acme Ltd", ref: "A-1" },
        replaceText: { "[●]": "8" },
        ...args,
      },
    )
  ).unwrap();
  const bytes = await outcome.bytes();
  if (bytes === null) throw new Error("expected a document");
  return {
    report: outcome.report,
    document: (await packageTexts(bytes)).get("word/document.xml") ?? "",
  };
};

describe("fill_template unhighlight", () => {
  test("keeps the highlighting of replaced text by default", async () => {
    const { report, document } = await fillMarked({});
    expect(report).not.toHaveProperty("unhighlighted");
    expect(document).toContain(
      '<w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve">Dated 8 December 2026',
    );
    expect(document).toContain('w:fill="ffff00"');
  });

  test("drops highlighting and highlighter shading from the runs that held replaced text only", async () => {
    const { report, document } = await fillMarked({ unhighlight: true });
    expect(report).toMatchObject({
      fields: { party: 1, ref: 1, "[●]": 1 },
      unhighlighted: 2,
    });
    expect(document).toContain(
      '<w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Dated 8 December 2026',
    );
    expect(document).toContain(
      '<w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Acme Ltd',
    );
    // A dark fill behind light text is not a highlighter mark: it stays.
    expect(document).toContain('w:fill="000080"');
    // A run that held no replaced text keeps its highlight.
    expect(document).toContain('<w:highlight w:val="green"/>');
    expect(document).not.toContain("yellow");
  });
});

describe("folio fill", () => {
  let dir = "";
  let cleanup: () => Promise<void> = () => Promise.resolve();

  beforeEach(async () => {
    ({ dir, cleanup } = await makeTempDir());
  });

  afterEach(async () => {
    await cleanup();
  });

  test("reads content and maps from files and writes a new document", async () => {
    const template = path.join(dir, "template.docx");
    await writeFile(template, await buildPackage(TEMPLATE));
    const before = await readFile(template);
    await writeFile(path.join(dir, "content.md"), MARKDOWN);
    await writeFile(path.join(dir, "styles.json"), JSON.stringify(STYLES));
    await writeFile(
      path.join(dir, "fields.json"),
      JSON.stringify({ party: "Acme Ltd" }),
    );
    const out = path.join(dir, "filing.docx");
    const io = captureIo();
    const code = await runFolioCli(
      [
        "fill",
        template,
        "--markdown",
        `@${path.join(dir, "content.md")}`,
        "--styles",
        `@${path.join(dir, "styles.json")}`,
        "--fields",
        `@${path.join(dir, "fields.json")}`,
        "--keep-from",
        "Signed:",
        "-o",
        out,
        "--no-expect-version",
      ],
      io.io,
    );
    expect(io.stderr()).toBe("");
    expect(code).toBe(0);
    expect(dataOf(io.stdout())["result"]).toMatchObject({
      report: { inserted: 10 },
    });
    expect(await readFile(template)).toEqual(before);
    const reviewer = await FolioDocxReviewer.fromBuffer(
      new Uint8Array(await readFile(out)).buffer,
    );
    expect(reviewer.getContentAsText()).toContain(
      "The claimant asks for costs.",
    );
  });

  test("--unhighlight drops the highlighting of replaced text", async () => {
    const template = path.join(dir, "template.docx");
    await writeFile(template, await buildPackage(MARKED_TEMPLATE));
    const out = path.join(dir, "filled.docx");
    const io = captureIo();
    const code = await runFolioCli(
      [
        "fill",
        template,
        "--markdown",
        "Body text.",
        "--replace-text",
        JSON.stringify({ "[●]": "8" }),
        "--unhighlight",
        "-o",
        out,
        "--no-expect-version",
      ],
      io.io,
    );
    expect(io.stderr()).toBe("");
    expect(code).toBe(0);
    expect(dataOf(io.stdout())["result"]).toMatchObject({
      report: { fields: { "[●]": 1 }, unhighlighted: 1 },
    });
    const document =
      (await packageTexts(await readFile(out))).get("word/document.xml") ?? "";
    expect(document).not.toContain('w:val="yellow"');
  });
});

describe("fill_template image blocks", () => {
  let dir = "";
  let cleanup: () => Promise<void> = () => Promise.resolve();

  beforeEach(async () => {
    ({ dir, cleanup } = await makeTempDir());
  });

  afterEach(async () => {
    await cleanup();
  });

  /** The template with a figure style and a Caption style whose id is localized. */
  const FIGURE_TEMPLATE: PackageFixture = {
    ...TEMPLATE,
    styles:
      `${TEMPLATE.styles ?? ""}${paragraphStyle("Figure")}` +
      '<w:style w:type="paragraph" w:styleId="Titulek"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style>',
  };

  const fillImages = async (args: Record<string, unknown>) =>
    runPackageRewrite(
      "fillTemplate",
      await buildPackage(FIGURE_TEMPLATE),
      args,
    );

  test("embeds a PNG inline between paragraphs, with alt text and a caption", async () => {
    const png = makePng({ width: 192, height: 96, dpi: 192 });
    const screenshot = path.join(dir, "screenshot.png");
    await writeFile(screenshot, png);
    const outcome = (
      await fillImages({
        blocks: [
          { type: "paragraph", text: "Before." },
          {
            type: "image",
            path: screenshot,
            alt: "Register <excerpt>",
            caption: ["Figure 1: ", { text: "register", italic: true }],
          },
          { type: "image", path: screenshot, width: 4, style: "Figure" },
          { type: "paragraph", text: "After." },
        ],
        styles: { image: "Normal" },
      })
    ).unwrap();
    const bytes = await outcome.bytes();
    if (bytes === null) throw new Error("expected a document");
    expect(outcome.report).toMatchObject({
      inserted: 5,
      warnings: ["1 section break in the replaced body went with it."],
    });
    const texts = await packageTexts(bytes);
    const document = texts.get("word/document.xml") ?? "";
    const drawings = [
      ...document.matchAll(/<w:drawing>.*?<\/w:drawing>/gu),
    ].map(([match]) => match);
    expect(drawings).toHaveLength(2);
    const [first = "", second = ""] = drawings;
    // One inch by half an inch at 192 dpi; the second is 4 cm wide.
    expect(first).toContain('<wp:extent cx="914400" cy="457200"/>');
    expect(second).toContain('<wp:extent cx="1440000" cy="720000"/>');
    expect(first).toContain(
      '<wp:docPr id="1" name="Picture 1" descr="Register &lt;excerpt&gt;"/>',
    );
    expect(second).toContain('<wp:docPr id="2" name="Picture 2"/>');
    expect(first).toContain("<pic:pic");
    const embed = /r:embed="([^"]+)"/u.exec(first)?.[1];
    expect(second).toContain(`r:embed="${embed ?? ""}"`);
    const rels = texts.get("word/_rels/document.xml.rels") ?? "";
    expect(rels).toContain(
      `Id="${embed ?? ""}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/folio-image-1.png"`,
    );
    expect(texts.get("[Content_Types].xml")).toContain(
      '<Default Extension="png" ContentType="image/png"/>',
    );
    const zip = await ZipArchive.read(bytes);
    const media = zip
      .entries()
      .find((entry) => entry.path === "word/media/folio-image-1.png");
    if (media === undefined) throw new Error("expected the media part");
    expect(Buffer.from(await media.bytes()).equals(Buffer.from(png))).toBe(
      true,
    );
    // Styles: the map's image style, the block's own, the localized caption.
    expect(document).toMatch(
      /<w:pStyle w:val="Normal"\/><w:keepNext\/>.*?<w:drawing>/u,
    );
    expect(document).toMatch(/<w:pStyle w:val="Titulek"\/>.*?Figure 1: /u);
    expect(document).toContain(
      '<w:pStyle w:val="Figure"/><w:spacing w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/>',
    );
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
    expect(reviewer.getContentAsText()).toContain("Figure 1: register");
  });

  test("refuses a file that is not a PNG or JPEG, and one that is missing", async () => {
    const gif = path.join(dir, "picture.gif");
    await writeFile(gif, "GIF89a not really");
    const wrong = await fillImages({ blocks: [{ type: "image", path: gif }] });
    expect(wrong.isErr() && wrong.error.code).toBe("invalid_input");
    const missing = await fillImages({
      blocks: [{ type: "image", path: path.join(dir, "none.png") }],
    });
    expect(missing.isErr() && missing.error.code).toBe("not_found");
  });
});

describe("fill_template layout", () => {
  /** The template with a numbered body style and a list level indented 720 twips. */
  const NUMBERED_TEMPLATE: PackageFixture = {
    ...TEMPLATE,
    styles:
      `${TEMPLATE.styles ?? ""}` +
      '<w:style w:type="paragraph" w:styleId="NumberedBody"><w:name w:val="NumberedBody"/><w:pPr><w:numPr><w:numId w:val="5"/></w:numPr></w:pPr></w:style>',
    numbering: (TEMPLATE.numbering ?? "").replace(
      '<w:lvlText w:val="%1."/></w:lvl>',
      '<w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>',
    ),
  };

  const fillNumbered = async (args: Record<string, unknown>) => {
    const outcome = (
      await runPackageRewrite(
        "fillTemplate",
        await buildPackage(NUMBERED_TEMPLATE),
        args,
      )
    ).unwrap();
    const bytes = await outcome.bytes();
    if (bytes === null) throw new Error("expected a document");
    const texts = await packageTexts(bytes);
    return {
      texts,
      document: texts.get("word/document.xml") ?? "",
      reviewer: await FolioDocxReviewer.fromBuffer(bytes.slice().buffer),
    };
  };

  test("a table after a numbered paragraph lines up with its text, leaves space after it, and can bold its header row", async () => {
    const { document } = await fillNumbered({
      blocks: [
        { type: "numberedParagraph", text: "First." },
        {
          type: "table",
          rows: [
            ["a", "b"],
            ["c", "d"],
          ],
          header: true,
        },
        { type: "numberedParagraph", text: "Second." },
        { type: "table", rows: [["e"]], indent: 1, spaceAfter: 0 },
        { type: "paragraph", text: "End." },
      ],
      styles: {
        numberedParagraph: { style: "BodyNumbered", numId: 5 },
        tableHeader: { run: { bold: true } },
      },
    });
    const tables = [...document.matchAll(/<w:tbl>.*?<\/w:tbl>/gu)].map(
      ([match]) => match,
    );
    const [first = "", second = ""] = tables;
    // A4 with 1 in margins is 9026 twips wide; the level's text starts at 720.
    expect(first).toContain('<w:tblW w:w="8306" w:type="dxa"/>');
    expect(first).toContain('<w:tblInd w:w="720" w:type="dxa"/>');
    expect(second).toContain('<w:tblInd w:w="567" w:type="dxa"/>');
    const rows = [...first.matchAll(/<w:tr>.*?<\/w:tr>/gu)].map(
      ([match]) => match,
    );
    expect(rows[0]).toContain("<w:b/>");
    expect(rows[1]).not.toContain("<w:b/>");
    expect(document).toMatch(
      /<w:spacing w:before="120"\/><\/w:pPr><w:r><w:t xml:space="preserve">Second\./u,
    );
    expect(document).toMatch(
      /<w:p [^>]*><w:r><w:t xml:space="preserve">End\./u,
    );
  });

  test("a text block states spacing, alignment and keep-with-next over its style", async () => {
    const { document } = await fillNumbered({
      blocks: [
        {
          type: "paragraph",
          text: "Spaced.",
          spaceBefore: 0,
          spaceAfter: 12,
          align: "justify",
        },
        { type: "table", rows: [["a"]] },
        { type: "paragraph", text: "Tight.", spaceBefore: 0, keepNext: true },
        { type: "heading", level: 2, text: "Loose", keepNext: false },
        { type: "bullet", text: "Item.", keepLines: true, align: "right" },
      ],
      styles: STYLES,
    });
    const pPr = (text: string): string =>
      new RegExp(
        `<w:pPr>((?:(?!</w:pPr>).)*)</w:pPr><w:r><w:t xml:space="preserve">${text}`,
        "u",
      ).exec(document)?.[1] ?? "";
    expect(pPr("Spaced")).toContain(
      '<w:spacing w:before="0" w:after="240"/><w:jc w:val="both"/>',
    );
    // The space a block states wins over the space a table leaves after it.
    expect(pPr("Tight")).toBe('<w:keepNext/><w:spacing w:before="0"/>');
    expect(pPr("Loose")).toContain('<w:keepNext w:val="0"/>');
    expect(pPr("Item")).toMatch(
      /<w:keepLines\/>.*<w:numPr>.*<\/w:numPr><w:jc w:val="right"\/>/u,
    );
    const report = await runPackageRewrite(
      "fillTemplate",
      await buildPackage(NUMBERED_TEMPLATE),
      { blocks: [{ type: "paragraph", text: "x", spacing: 3 }] },
    );
    expect(report.unwrap().report).toMatchObject({
      warnings: expect.arrayContaining([
        expect.stringContaining('blocks[0] (paragraph) ignores "spacing"'),
      ]),
    });
    for (const block of [
      { type: "paragraph", text: "x", spaceAfter: -1 },
      { type: "paragraph", text: "x", align: "both" },
      { type: "heading", text: "x", keepNext: "yes" },
    ]) {
      const refused = await runPackageRewrite(
        "fillTemplate",
        await buildPackage(NUMBERED_TEMPLATE),
        { blocks: [block] },
      );
      expect(refused.isErr() && refused.error.code).toBe("invalid_input");
    }
  });

  test("defineStyles adds a paragraph style and changes one, before the content is styled", async () => {
    const { texts, document, reviewer } = await fillNumbered({
      blocks: [
        { type: "paragraph", text: "Argued." },
        { type: "paragraph", style: "Quote", text: "Quoted." },
      ],
      styles: { paragraph: "Argument" },
      defineStyles: {
        Argument: {
          name: "Argument body",
          spaceAfter: 12,
          align: "justify",
          keepLines: true,
        },
        Quote: {
          basedOn: "Argument",
          spaceBefore: 6,
          keepNext: false,
          run: { size: 10.5, italic: true },
        },
      },
    });
    const styles = texts.get("word/styles.xml") ?? "";
    const styleXml = (id: string): string =>
      new RegExp(
        `<w:style [^>]*w:styleId="${id}"[^>]*>.*?</w:style>`,
        "u",
      ).exec(styles)?.[0] ?? "";
    expect(styleXml("Argument")).toBe(
      '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Argument"><w:name w:val="Argument body"/><w:basedOn w:val="Normal"/><w:qFormat/>' +
        '<w:pPr><w:keepLines/><w:spacing w:after="240"/><w:jc w:val="both"/></w:pPr></w:style>',
    );
    expect(styleXml("Quote")).toBe(
      '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Argument"/>' +
        '<w:pPr><w:keepNext w:val="0"/><w:spacing w:before="120"/></w:pPr><w:rPr><w:i/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:style>',
    );
    expect(document).toContain(
      '<w:pStyle w:val="Argument"/></w:pPr><w:r><w:t xml:space="preserve">Argued.',
    );
    expect(
      paragraphs(reviewer).find(({ text }) => text === "Quoted.")?.style,
    ).toBe("Quote");

    for (const [defineStyles, message] of [
      [{ Other: { basedOn: "Missing" } }, "no paragraph style"],
      [{ TableGrid: { align: "left" } }, "table style"],
      [{ Normal: { basedOn: "Title" } }, "its own base"],
      [{ Other: { fontSize: 3 } }, 'has no "fontSize"'],
      [{ Other: { run: { size: 0 } } }, "more than 0"],
    ] as const) {
      const refused = await runPackageRewrite(
        "fillTemplate",
        await buildPackage(NUMBERED_TEMPLATE),
        { blocks: [{ type: "paragraph", text: "x" }], defineStyles },
      );
      expect(refused.isErr() && refused.error.message).toContain(message);
    }
  });

  test("numId 0 keeps a style but turns its numbering off", async () => {
    const { document, reviewer } = await fillNumbered({
      blocks: [
        { type: "paragraph", style: "NumberedBody", numId: 0, text: "Plain." },
        { type: "paragraph", style: "NumberedBody", text: "Numbered." },
        { type: "quote", text: "Quoted." },
      ],
      styles: { quote: { style: "NumberedBody", numId: 0 } },
    });
    expect(document).toContain(
      '<w:pStyle w:val="NumberedBody"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>',
    );
    const listed = paragraphs(reviewer).filter(({ text }) =>
      ["Plain.", "Numbered.", "Quoted."].includes(text),
    );
    expect(listed.map(({ text, list }) => [text, list?.numId])).toEqual([
      ["Plain.", undefined],
      ["Numbered.", 5],
      ["Quoted.", undefined],
    ]);
    const refused = await runPackageRewrite(
      "fillTemplate",
      await buildPackage(NUMBERED_TEMPLATE),
      { blocks: [{ type: "paragraph", text: "x", numId: 99 }] },
    );
    expect(refused.isErr() && refused.error.code).toBe("invalid_input");
  });

  test("lang marks the inserted runs and their footnotes, not the kept ones", async () => {
    const { document, texts } = await fillNumbered({
      markdown: "## Facts\n\nText[^1].\n\n[^1]: A note.",
      lang: "cs-CZ",
    });
    expect(document).toMatch(
      /<w:rPr><w:lang w:val="cs-CZ"\/><\/w:rPr><w:t xml:space="preserve">Text/u,
    );
    expect(document).toMatch(/<w:r><w:t xml:space="preserve">Counsel/u);
    expect(texts.get("word/footnotes.xml")).toMatch(
      /<w:lang w:val="cs-CZ"\/><\/w:rPr><w:t xml:space="preserve">A note/u,
    );
    const refused = await runPackageRewrite(
      "fillTemplate",
      await buildPackage(NUMBERED_TEMPLATE),
      { markdown: "x", lang: "Czech!" },
    );
    expect(refused.isErr() && refused.error.code).toBe("invalid_input");
  });
});

describe("folio fill image paths", () => {
  let dir = "";
  let cleanup: () => Promise<void> = () => Promise.resolve();

  beforeEach(async () => {
    ({ dir, cleanup } = await makeTempDir());
  });

  afterEach(async () => {
    await cleanup();
  });

  test("an image path in a blocks file resolves beside that file", async () => {
    const template = path.join(dir, "template.docx");
    await writeFile(template, await buildPackage(TEMPLATE));
    const exhibits = path.join(dir, "exhibits");
    await mkdir(exhibits);
    await writeFile(
      path.join(exhibits, "shot.png"),
      makePng({ width: 4, height: 2 }),
    );
    await writeFile(
      path.join(exhibits, "blocks.json"),
      JSON.stringify([{ type: "image", path: "shot.png" }]),
    );
    const out = path.join(dir, "filing.docx");
    const io = captureIo();
    const code = await runFolioCli(
      [
        "fill",
        template,
        "--blocks",
        `@${path.join(exhibits, "blocks.json")}`,
        "-o",
        out,
        "--no-expect-version",
      ],
      io.io,
    );
    expect(io.stderr()).toBe("");
    expect(code).toBe(0);
    const texts = await packageTexts(new Uint8Array(await readFile(out)));
    expect(texts.has("word/media/folio-image-1.png")).toBe(true);
  });
});
