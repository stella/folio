import { describe, expect, setDefaultTimeout, test } from "bun:test";

import { FolioDocxReviewer } from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import {
  buildPackage,
  type PackageFixture,
  packageTexts,
} from "./__tests__/package-fixtures";
import { runPackageRewrite } from "./package-rewrite";

setDefaultTimeout(DISK_SYNC_TEST_TIMEOUT_MS);

const p = (id: string, text: string, properties = ""): string =>
  `<w:p w14:paraId="${id}" w14:textId="77777777">${properties === "" ? "" : `<w:pPr>${properties}</w:pPr>`}${text === "" ? "" : `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`}</w:p>`;
const pStyle = (id: string): string => `<w:pStyle w:val="${id}"/>`;
const numbered = (id: string, numId: number, level: number): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/>` +
  `<w:pPr><w:numPr><w:ilvl w:val="${String(level)}"/><w:numId w:val="${String(numId)}"/></w:numPr></w:pPr></w:style>`;
const lvl = (level: number, format: string, text: string): string =>
  `<w:lvl w:ilvl="${String(level)}"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/></w:lvl>`;
const cell = (content: string, mark = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:pPr>${pStyle("FormText")}${mark === "" ? "" : `<w:rPr>${mark}</w:rPr>`}</w:pPr>${content === "" ? "" : `<w:r><w:t>${content}</w:t></w:r>`}</w:p></w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;

/**
 * A memo template: a title, a form table of labels with empty value cells,
 * a separator paragraph, then sample headings. Headings and numbered
 * paragraphs take their numbering from their styles, as many firm templates
 * do; the footnote styles are absent.
 */
const MEMO: PackageFixture = {
  body:
    p("10000001", "MEMO", pStyle("FormText")) +
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
    row(cell("From:"), cell("", '<w:lang w:val="en-GB"/>')) +
    row(cell("To:"), cell("")) +
    row(cell("Ref:"), cell("Old value")) +
    row(cell("Copy:"), cell("")) +
    row(cell("Copy:"), cell("")) +
    `</w:tbl>` +
    p("10000002", "", pStyle("FormText")) +
    p("10000003", "Sample heading", pStyle("FirmHeading1")) +
    p("10000004", "Sample text", pStyle("FirmNumbered")),
  styles:
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="FormText"><w:name w:val="FormText"/></w:style>' +
    numbered("FirmHeading1", 6, 0).replace(
      "<w:pPr>",
      '<w:pPr><w:outlineLvl w:val="0"/>',
    ) +
    numbered("FirmHeading2", 6, 1) +
    numbered("FirmItem", 6, 4) +
    numbered("FirmNumbered", 7, 0),
  numbering:
    '<w:abstractNum w:abstractNumId="3">' +
    lvl(0, "decimal", "%1.") +
    lvl(1, "decimal", "%1.%2.") +
    lvl(2, "decimal", "%1.%2.%3.") +
    lvl(3, "lowerLetter", "%4)") +
    lvl(4, "lowerRoman", "(%5)") +
    "</w:abstractNum>" +
    `<w:abstractNum w:abstractNumId="2">${lvl(0, "decimal", "[%1.]")}</w:abstractNum>` +
    '<w:num w:numId="6"><w:abstractNumId w:val="3"/></w:num>' +
    '<w:num w:numId="7"><w:abstractNumId w:val="2"/></w:num>',
  settings: '<w:defaultTabStop w:val="720"/><w:compat/>',
};

const STYLES = {
  h1: { style: "FirmHeading1", run: { smallCaps: true } },
  h2: "FirmHeading2",
  numberedParagraph: "FirmNumbered",
};

const fill = async (
  args: Record<string, unknown>,
  fixture: PackageFixture = MEMO,
) => {
  const outcome = (
    await runPackageRewrite("fillTemplate", await buildPackage(fixture), {
      styles: STYLES,
      ...args,
    })
  ).unwrap();
  const bytes = await outcome.bytes();
  if (bytes === null) throw new Error("expected a document");
  const texts = await packageTexts(bytes);
  return {
    report: outcome.report,
    texts,
    document: texts.get("word/document.xml") ?? "",
    reviewer: await FolioDocxReviewer.fromBuffer(bytes.slice().buffer),
  };
};

const refuse = async (
  args: Record<string, unknown>,
  fixture: PackageFixture = MEMO,
): Promise<string | false> => {
  const outcome = await runPackageRewrite(
    "fillTemplate",
    await buildPackage(fixture),
    {
      styles: STYLES,
      ...args,
    },
  );
  return outcome.isErr() && outcome.error.code;
};

/** Each complex field's instruction and the result it shows, in order. */
const fields = (xml: string): [string, string][] =>
  [
    ...xml.matchAll(
      /<w:instrText[^>]*>([^<]*)<\/w:instrText>.*?<w:fldChar w:fldCharType="separate"\/><\/w:r><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t[^>]*>([^<]*)<\/w:t>/gu,
    ),
  ].map((match) => [(match[1] ?? "").trim(), match[2] ?? ""]);

/** The labels the document model shows for the body's numbered paragraphs. */
const labels = (reviewer: FolioDocxReviewer): string[] =>
  reviewer
    .snapshot()
    .blocks.flatMap((block) =>
      block.kind !== "diagnostic" && block.displayLabel !== undefined
        ? [`${block.displayLabel} ${block.text}`]
        : [],
    );

describe("fill_template footnotes", () => {
  test("a template without notes gets a footnotes part, its separators and the built-in note styles", async () => {
    const { texts, document } = await fill({
      blocks: [
        {
          type: "paragraph",
          runs: [
            "Claim",
            { footnote: ["See ", { text: "the Act", italic: true }, "."] },
            " stands.",
          ],
        },
      ],
    });
    const notes = texts.get("word/footnotes.xml") ?? "";
    expect(notes).toContain('<w:footnote w:type="separator" w:id="-1">');
    expect(notes).toContain(
      '<w:footnote w:type="continuationSeparator" w:id="0">',
    );
    expect(notes).toMatch(
      /<w:footnote w:id="1"><w:p[^>]*><w:pPr><w:pStyle w:val="FootnoteText"\/><\/w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteRef\/><\/w:r><w:r><w:t xml:space="preserve"> <\/w:t><\/w:r><w:r><w:t xml:space="preserve">See <\/w:t><\/w:r><w:r><w:rPr><w:i\/><\/w:rPr><w:t xml:space="preserve">the Act<\/w:t>/u,
    );
    expect(document).toContain(
      '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>',
    );
    expect(texts.get("word/_rels/document.xml.rels")).toContain(
      'relationships/footnotes" Target="footnotes.xml"',
    );
    expect(texts.get("[Content_Types].xml")).toContain(
      '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
    );
    expect(texts.get("word/settings.xml")).toContain(
      '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:compat/>',
    );
    const styles = texts.get("word/styles.xml") ?? "";
    expect(styles).toContain(
      '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/>',
    );
    expect(styles).toContain(
      '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>',
    );
  });

  test("notes append to the template's notes and take its localized note styles, or the mapped ones", async () => {
    const localized: PackageFixture = {
      ...MEMO,
      styles:
        (MEMO.styles ?? "") +
        '<w:style w:type="paragraph" w:styleId="Textpoznpodarou"><w:name w:val="footnote text"/></w:style>' +
        '<w:style w:type="character" w:styleId="Znakapoznpodarou"><w:name w:val="Footnote Reference"/></w:style>' +
        '<w:style w:type="paragraph" w:styleId="NoteBody"><w:name w:val="NoteBody"/></w:style>',
      footnotes:
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
        '<w:footnote w:id="4"><w:p><w:r><w:t>Kept note</w:t></w:r></w:p></w:footnote>',
    };
    const { texts } = await fill(
      { blocks: [{ type: "paragraph", runs: ["A", { footnote: "New" }] }] },
      localized,
    );
    const notes = texts.get("word/footnotes.xml") ?? "";
    expect(notes).toContain("Kept note");
    expect(notes).toMatch(
      /<w:footnote w:id="5"><w:p[^>]*><w:pPr><w:pStyle w:val="Textpoznpodarou"\/><\/w:pPr><w:r><w:rPr><w:rStyle w:val="Znakapoznpodarou"\/>/u,
    );
    expect(texts.get("word/styles.xml")).not.toContain("FootnoteText");
    const mapped = await fill(
      {
        blocks: [{ type: "paragraph", runs: ["A", { footnote: "New" }] }],
        styles: { ...STYLES, footnoteText: "NoteBody" },
      },
      localized,
    );
    expect(mapped.texts.get("word/footnotes.xml")).toContain(
      '<w:pStyle w:val="NoteBody"/>',
    );
  });

  test("Markdown footnotes become notes; an undefined one is refused", async () => {
    const { texts, reviewer } = await fill({
      markdown:
        "# Facts\n\nThe deal closed.[^close] It held.[^held]\n\n[^close]: On *1 May*.\n[^held]: See the\n    second report.\n",
    });
    const notes = texts.get("word/footnotes.xml") ?? "";
    expect(notes).toMatch(/On <\/w:t>.*<w:i\/>.*1 May/u);
    expect(notes).toContain("See the second report.");
    expect(
      reviewer
        .snapshot()
        .blocks.some(
          (block) =>
            block.kind !== "diagnostic" && block.text.includes("[^close]"),
        ),
    ).toBe(false);
    expect(await refuse({ markdown: "Text.[^none]\n" })).toBe("invalid_input");
  });
});

describe("fill_template cross-references", () => {
  const BLOCKS = [
    { type: "heading", level: 1, text: "Facts" },
    { type: "heading", level: 2, text: "The deal", bookmark: "deal" },
    { type: "numberedParagraph", text: "It closed.", bookmark: "closed" },
    {
      type: "numberedParagraph",
      runs: [
        "See ",
        { ref: "deal" },
        ", paragraph ",
        { ref: "closed", format: "number" },
        ", item ",
        { ref: "second", format: "fullNumber" },
        " (",
        { ref: "second", format: "number", bold: true },
        "), and ",
        { ref: "deal", format: "text" },
        { footnote: "The source.", bookmark: "source" },
        ".",
      ],
    },
    { type: "paragraph", style: "FirmItem", text: "first", restart: true },
    {
      type: "paragraph",
      style: "FirmItem",
      text: "second",
      bookmark: "second",
    },
    {
      type: "paragraph",
      runs: [
        "As footnote ",
        { ref: "source" },
        " says",
        { footnote: ["Compare ", { ref: "deal" }, "."] },
        ".",
      ],
    },
  ];

  test("REF and NOTEREF fields name generated bookmarks and show their targets' numbers", async () => {
    const { document, texts } = await fill({ blocks: BLOCKS });
    expect(fields(document)).toEqual([
      ["REF _Ref100000001 \\w \\h", "1.1"],
      ["REF _Ref100000002 \\n \\h", "[1.]"],
      // A level whose text shows only itself follows the level above it.
      ["REF _Ref100000004 \\w \\h", "1.1(ii)"],
      ["REF _Ref100000004 \\n \\h", "(ii)"],
      ["REF _Ref100000001 \\h", "The deal"],
      ["NOTEREF _Ref100000003 \\h", "1"],
    ]);
    expect(fields(texts.get("word/footnotes.xml") ?? "")).toEqual([
      ["REF _Ref100000001 \\w \\h", "1.1"],
    ]);
    expect(document).toMatch(
      /<w:bookmarkStart w:id="\d+" w:name="_Ref100000001"\/><w:r><w:t xml:space="preserve">The deal<\/w:t><\/w:r><w:bookmarkEnd w:id="\d+"\/>/u,
    );
    expect(document).toMatch(
      /<w:bookmarkStart w:id="\d+" w:name="_Ref100000003"\/><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteReference w:id="1"\/><\/w:r><w:bookmarkEnd/u,
    );
    expect(document).toMatch(
      /<w:r><w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">\(ii\)<\/w:t><\/w:r>/u,
    );
  });

  test("a reference to an unknown bookmark, or a block format on a footnote, is refused", async () => {
    expect(
      await refuse({
        blocks: [{ type: "paragraph", runs: [{ ref: "nowhere" }] }],
      }),
    ).toBe("not_found");
    expect(
      await refuse({
        blocks: [
          {
            type: "paragraph",
            runs: [
              { footnote: "n", bookmark: "n" },
              { ref: "n", format: "fullNumber" },
            ],
          },
        ],
      }),
    ).toBe("invalid_input");
    expect(
      await refuse({
        blocks: [{ type: "paragraph", runs: [{ ref: "x", format: "page" }] }],
      }),
    ).toBe("invalid_input");
    expect(
      await refuse({
        blocks: [
          { type: "paragraph", runs: [{ footnote: [{ footnote: "deep" }] }] },
        ],
      }),
    ).toBe("invalid_input");
  });
});

describe("fill_template list restarts", () => {
  test("restart starts a style-numbered level over in a new instance of its abstract numbering", async () => {
    const { texts, reviewer } = await fill({
      blocks: [
        { type: "heading", level: 1, text: "Facts" },
        { type: "paragraph", style: "FirmItem", text: "a", restart: true },
        { type: "paragraph", style: "FirmItem", text: "b" },
        { type: "numberedParagraph", text: "Between." },
        { type: "paragraph", style: "FirmItem", text: "c", restart: true },
        { type: "paragraph", style: "FirmItem", text: "d" },
        { type: "heading", level: 1, text: "Law" },
      ],
    });
    expect(labels(reviewer)).toEqual([
      "1. Facts",
      "(i) a",
      "(ii) b",
      "[1.] Between.",
      "(i) c",
      "(ii) d",
      "2. Law",
    ]);
    expect(texts.get("word/numbering.xml")).toContain(
      '<w:num w:numId="8"><w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="4"><w:startOverride w:val="1"/></w:lvlOverride></w:num>' +
        '<w:num w:numId="9"><w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="4"><w:startOverride w:val="1"/></w:lvlOverride></w:num>',
    );
  });

  test("a restart on a block without numbering warns", async () => {
    const { report } = await fill({
      blocks: [{ type: "paragraph", text: "x", restart: true }],
    });
    expect(report).toMatchObject({
      warnings: [expect.stringContaining("no numbering")],
    });
  });
});

describe("fill_template form cells, run formats and templates", () => {
  test("cells fill the empty cell right of each label, with the cell's paragraph mark formatting", async () => {
    const { document } = await fill({
      blocks: [{ type: "heading", level: 1, text: "Facts" }],
      cells: {
        "From:": "Counsel",
        "To:": ["The ", { text: "client", bold: true }],
      },
    });
    expect(document).toContain(
      '<w:pPr><w:pStyle w:val="FormText"/><w:rPr><w:lang w:val="en-GB"/></w:rPr></w:pPr><w:r><w:rPr><w:lang w:val="en-GB"/></w:rPr><w:t xml:space="preserve">Counsel</w:t></w:r></w:p>',
    );
    expect(document).toContain(
      '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">client</w:t></w:r>',
    );
    // The separator paragraph before the first heading stays.
    expect(document).toContain('w14:paraId="10000002"');
  });

  test("cells refuse a missing or repeated label and a filled cell, unless overwriting", async () => {
    const blocks = [{ type: "heading", level: 1, text: "Facts" }];
    expect(await refuse({ blocks, cells: { "Date:": "x" } })).toBe("not_found");
    expect(await refuse({ blocks, cells: { "Copy:": "x" } })).toBe(
      "invalid_input",
    );
    expect(await refuse({ blocks, cells: { "Ref:": "x" } })).toBe(
      "operation_rejected",
    );
    const { document } = await fill({
      blocks,
      cells: { "Ref:": "New value" },
      overwriteCells: true,
    });
    expect(document).toContain("New value");
    expect(document).not.toContain("Old value");
  });

  test("run formats apply per run and per construct, to the runs and the paragraph mark", async () => {
    const { document } = await fill({
      blocks: [
        {
          type: "heading",
          level: 1,
          runs: [
            "Facts ",
            { text: "and law", smallCaps: false, underline: true },
          ],
        },
        {
          type: "paragraph",
          runs: [
            "x",
            { text: "2", superscript: true },
            { text: "AB", caps: true },
            " § 1",
          ],
        },
      ],
    });
    expect(document).toContain(
      '<w:pPr><w:pStyle w:val="FirmHeading1"/><w:rPr><w:smallCaps/></w:rPr></w:pPr><w:r><w:rPr><w:smallCaps/></w:rPr><w:t xml:space="preserve">Facts </w:t></w:r><w:r><w:rPr><w:smallCaps w:val="0"/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">and law</w:t></w:r>',
    );
    expect(document).toContain(
      '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t xml:space="preserve">2</w:t></w:r><w:r><w:rPr><w:caps/></w:rPr>',
    );
    expect(document).toContain(" § 1");
    expect(
      await refuse({
        blocks: [
          {
            type: "paragraph",
            runs: [{ text: "x", superscript: true, subscript: true }],
          },
        ],
      }),
    ).toBe("invalid_input");
  });

  test("a .dotx template yields a document", async () => {
    const { texts } = await fill(
      { blocks: [{ type: "heading", level: 1, text: "Facts" }] },
      {
        ...MEMO,
        mainContentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
      },
    );
    const types = texts.get("[Content_Types].xml") ?? "";
    expect(types).toContain(
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
    );
    expect(types).not.toContain("template.main+xml");
  });
});
