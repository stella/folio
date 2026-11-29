import {
  afterEach,
  beforeEach,
  describe,
  expect,
  setDefaultTimeout,
  test,
} from "bun:test";
import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";

import {
  FolioDocxReviewer,
  type FolioDocxReviewerOptions,
} from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import { makeTempDir } from "./__tests__/fixtures";
import { captureIo, dataOf } from "./__tests__/io";
import {
  buildPackage,
  type PackageFixture,
  packageTexts,
} from "./__tests__/package-fixtures";
import { runFolioCli } from "./cli";
import { tableColumnWidths } from "./fill-template";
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
        expect(no).toBeGreaterThanOrEqual(2 * 110 + 216);
        expect(status).toBeGreaterThanOrEqual(6 * 110 + 216);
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
      /<w:tblPr><w:tblStyle w:val="TableGrid"\/><w:tblW w:w="5000" w:type="pct"\/><w:tblLook w:val="0420" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"\/><\/w:tblPr>/u,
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
      /<\/w:tblBorders><w:tblLook w:val="0400" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"\/><\/w:tblPr>/u,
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

describe("tableColumnWidths", () => {
  test("columns too many for their words still sum to the width", () => {
    const words = Array.from({ length: 20 }, () => "Unbreakable");
    const widths = tableColumnWidths([words], 20, 9026, 110);
    expect(widths.reduce((sum, width) => sum + width, 0)).toBe(9026);
    expect(new Set(widths).size).toBeLessThanOrEqual(2);
  });

  test("a narrow table grows its columns in proportion", () => {
    expect(tableColumnWidths([["ab", "abcd"]], 2, 1000, 10)).toEqual([
      479, 521,
    ]);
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
});
