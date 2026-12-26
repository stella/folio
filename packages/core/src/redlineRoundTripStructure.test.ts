/**
 * A redline resolves to each version, paragraph by paragraph, for shapes
 * whose drift a text-only check misses.
 *
 * Text typed straight before or after a field into the run that holds the
 * field's own character; a grammar mark beside a field the comparison
 * restores; a hyphen element in a paragraph the revision adds beside such a
 * field; list paragraphs whose indentation comes from their numbering level,
 * handed from one paragraph to another as a mark is taken over or removed;
 * and range boundaries (bookmarks, comment ranges) the revision has where the
 * base has none, which no revision can move.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "./ai-edits/headless";
import { getCompareSkipDisposition } from "./compare/compare";
import { parseDocx } from "./docx/parser";
import { generateRedlineDocx } from "./redline";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const PKG_REL_NS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:pPr><w:spacing w:after="120"/></w:pPr></w:style>' +
  [1, 2, 3]
    .map(
      (level) =>
        `<w:style w:type="paragraph" w:styleId="Level${String(level)}"><w:name w:val="Level ${String(level)}"/><w:basedOn w:val="Body"/>` +
        `<w:pPr><w:numPr><w:ilvl w:val="${String(level - 1)}"/><w:numId w:val="2"/></w:numPr></w:pPr></w:style>`,
    )
    .join("");
const NUMBERING =
  '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>' +
  [
    [0, "lowerLetter", 851, 851],
    [1, "lowerRoman", 1701, 850],
    [2, "upperLetter", 2552, 851],
  ]
    .map(
      ([level, format, left, hanging]) =>
        `<w:lvl w:ilvl="${String(level)}"><w:start w:val="1"/><w:numFmt w:val="${String(format)}"/>` +
        `<w:pStyle w:val="Level${String(Number(level) + 1)}"/><w:lvlText w:val="(%${String(Number(level) + 1)})"/>` +
        `<w:pPr><w:ind w:left="${String(left)}" w:hanging="${String(hanging)}"/></w:pPr></w:lvl>`,
    )
    .join("") +
  '</w:abstractNum><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>';

type Package = { body: string; comments?: Readonly<Record<number, string>> };

const build = async ({ body, comments }: Package): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="${CT}.styles+xml"/>` +
      `<Override PartName="/word/numbering.xml" ContentType="${CT}.numbering+xml"/>` +
      (comments
        ? `<Override PartName="/word/comments.xml" ContentType="${CT}.comments+xml"/>`
        : "") +
      "</Types>",
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>` +
      `<Relationship Id="rId2" Type="${REL}/numbering" Target="numbering.xml"/>` +
      (comments
        ? `<Relationship Id="rId3" Type="${REL}/comments" Target="comments.xml"/>`
        : "") +
      "</Relationships>",
  );
  zip.set(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}">${STYLES}</w:styles>`,
  );
  zip.set(
    "word/numbering.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W_NS}">${NUMBERING}</w:numbering>`,
  );
  if (comments) {
    zip.set(
      "word/comments.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W_NS}">` +
        Object.entries(comments)
          .map(
            ([id, text]) =>
              `<w:comment w:id="${id}" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"><w:p>${run(text)}</w:p></w:comment>`,
          )
          .join("") +
        "</w:comments>",
    );
  }
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      body +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>',
  );
  return (await zip.generate({ compression: "store" })).slice().buffer;
};

const run = (text: string): string =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (inner: string, properties = ""): string =>
  `<w:p>${properties ? `<w:pPr>${properties}</w:pPr>` : ""}${inner}</w:p>`;
const LANG = '<w:rPr><w:lang w:val="en-GB"/></w:rPr>';

/** A cross-reference whose `end` character shares its run with `after`. */
const reference = (bookmark: number, shown: string, after = ""): string =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> REF _Ref${String(bookmark)} \\h \\r </w:instrText></w:r>` +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(shown)}` +
  `<w:r>${after ? LANG : ""}<w:fldChar w:fldCharType="end"/>${after ? `<w:t xml:space="preserve">${after}</w:t>` : ""}</w:r>`;
const GRAMMAR_START = '<w:proofErr w:type="gramStart"/>';
const GRAMMAR_END = '<w:proofErr w:type="gramEnd"/>';

const listParagraph = (level: 1 | 2 | 3, text: string, after = 60): string =>
  paragraph(
    run(text),
    `<w:pStyle w:val="Level${String(level)}"/><w:numPr><w:ilvl w:val="${String(level - 1)}"/><w:numId w:val="2"/></w:numPr><w:spacing w:after="${String(after)}"/>`,
  );
const definitionsTable = (definitions: readonly string[]): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="6000"/></w:tblGrid>' +
  definitions
    .map(
      (definition, index) =>
        `<w:tr><w:tc>${paragraph(run(`“Party ${String(index)}”`))}</w:tc><w:tc>${paragraph(run("means:"))}${definition}</w:tc></w:tr>`,
    )
    .join("") +
  "</w:tbl><w:p/>";

const documentXml = async (buffer: ArrayBuffer): Promise<string> => {
  const entry = (await ZipArchive.read(buffer)).entry("word/document.xml");
  if (!entry) throw new Error("expected word/document.xml");
  return await entry.text();
};

const PARAGRAPH = /<w:p(?: [^>]*)?\/>|<w:p[ >][\s\S]*?<\/w:p>/g;
const READABLE =
  /<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:(noBreakHyphen|softHyphen|tab|sym)\b[^>]*\/>|<w:fldChar w:fldCharType="(\w+)"/g;

/**
 * Each paragraph as what a reader sees and a field holds — text, hyphen and
 * symbol elements, field characters — and its own indentation, style, list
 * level and spacing, as the package states them.
 */
const paragraphsOf = (xml: string) =>
  (xml.match(PARAGRAPH) ?? []).map((paragraphXml) => {
    const properties = (
      /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(paragraphXml)?.[1] ?? ""
    )
      .replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/, "")
      .replace(/<w:rPr>[\s\S]*?<\/w:rPr>/, "");
    const stated = (element: string) =>
      new RegExp(`<w:${element} [^>]*/>`).exec(properties)?.[0] ?? null;
    return {
      content: [...paragraphXml.matchAll(READABLE)]
        .map(
          ([, text, element, field]) =>
            text ?? (element ? `{${element}}` : `{field ${String(field)}}`),
        )
        .join(""),
      indentation: stated("ind"),
      style: stated("pStyle"),
      level: stated("ilvl"),
      spacing: stated("spacing"),
    };
  });

const resolved = async (
  buffer: ArrayBuffer,
  action: "accept" | "reject",
): Promise<ArrayBuffer> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
  if (action === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  return await reviewer.toBuffer();
};

/** Redline the pair; each resolution reads paragraph for paragraph as its version. */
const expectRoundTrip = async (base: Package, revised: Package) => {
  const baseBuffer = await build(base);
  const revisedBuffer = await build(revised);
  const result = await generateRedlineDocx(baseBuffer, revisedBuffer, {
    timestamp: "2026-01-01T00:00:00Z",
  });
  expect(result.verification).toEqual({ status: "verified" });
  // An operation the applier writes nothing for leaves the redline standing;
  // the verification and the paragraphs below say whether it is exact.
  expect(
    result.skipped.filter(
      ({ reason }) => getCompareSkipDisposition(reason) === "fatal",
    ),
  ).toEqual([]);
  expect(
    paragraphsOf(await documentXml(await resolved(result.buffer, "accept"))),
  ).toEqual(paragraphsOf(await documentXml(revisedBuffer)));
  expect(
    paragraphsOf(await documentXml(await resolved(result.buffer, "reject"))),
  ).toEqual(paragraphsOf(await documentXml(baseBuffer)));
  return result;
};

describe("text sharing a run with a field character", () => {
  test("is read as text before, inside and after the field", async () => {
    const document = await parseDocx(
      await build({
        body: paragraph(
          '<w:r><w:t xml:space="preserve">See (</w:t><w:fldChar w:fldCharType="begin"/></w:r>' +
            '<w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>1.2</w:t></w:r>' +
            '<w:r><w:fldChar w:fldCharType="end"/><w:t xml:space="preserve">) applies.</w:t></w:r>',
        ),
      }),
    );
    const [first] = document.package.document.content;
    if (first?.type !== "paragraph") throw new Error("expected a paragraph");
    const textOf = (runs: readonly unknown[]): string =>
      JSON.stringify(runs)
        .match(/"text":"[^"]*"/g)
        ?.join("") ?? "";
    expect(first.content.map((item) => item.type)).toEqual([
      "run",
      "complexField",
      "run",
    ]);
    const [before, field, after] = first.content;
    expect(textOf([before])).toBe('"text":"See ("');
    expect(field?.type === "complexField" && textOf(field.fieldResult)).toBe(
      '"text":"1.2"',
    );
    expect(textOf([after])).toBe('"text":") applies."');
  });

  test("hides text beside an inner field that an enclosing field's code hides", async () => {
    // The outer field's code holds a simple field, so the outer field is read
    // as loose runs; the inner cross-reference still assembles.
    const shown = async (innerEnd: string, after: string) => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await build({
          body: paragraph(
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
              '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>' +
              '<w:fldSimple w:instr=" DOCPROPERTY Kind "><w:r><w:t>x</w:t></w:r></w:fldSimple>' +
              '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
              '<w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h </w:instrText></w:r>' +
              `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("1.2")}` +
              `<w:r><w:fldChar w:fldCharType="end"/>${innerEnd}</w:r>${after}` +
              `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("Shown")}` +
              '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
          ),
        }),
      );
      // Without the paragraph id the reader prefixes each line with.
      return reviewer.getContentAsText().replace(/^\[[0-9A-F]+\] /gm, "");
    };
    expect(await shown('<w:t xml:space="preserve"> = 1 </w:t>', "")).toBe(
      await shown("", run(" = 1 ")),
    );
  });

  test("keeps text typed after a cross-reference in the run of its end", async () => {
    await expectRoundTrip(
      {
        body:
          paragraph(run("See clause ") + reference(1, "1.2") + run(" here.")) +
          paragraph(run("End.")),
      },
      {
        body:
          paragraph(
            run("See clause ") +
              reference(1, "1.2", " (") +
              run("as amended) here."),
          ) + paragraph(run("End.")),
      },
    );
  });

  test("keeps it beside grammar marks and a second cross-reference", async () => {
    await expectRoundTrip(
      {
        body: paragraph(
          run("Under ") +
            reference(1, "1.2") +
            run(" and ") +
            reference(2, "3.4") +
            run(" the party pays."),
        ),
      },
      {
        body: paragraph(
          run("Under ") +
            reference(1, "1.2", " (") +
            GRAMMAR_START +
            run("or clause") +
            GRAMMAR_END +
            reference(2, "3.4") +
            run(") the party pays."),
        ),
      },
    );
  });

  test("keeps text typed before a field in the run of its begin", async () => {
    await expectRoundTrip(
      {
        body: paragraph(run("See clause ") + reference(1, "1.2") + run(" ok.")),
      },
      {
        body: paragraph(
          run("See ") +
            '<w:r><w:t xml:space="preserve">clause (</w:t><w:fldChar w:fldCharType="begin"/></w:r>' +
            '<w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h \\r </w:instrText></w:r>' +
            `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("1.2")}<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
            run(") ok."),
        ),
      },
    );
  });

  test("keeps a field written in one run with its result and following text", async () => {
    await expectRoundTrip(
      { body: paragraph(run("See ") + reference(1, "1.2") + run(" one.")) },
      {
        body: paragraph(
          run("See ") +
            '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve"> REF _Ref1 \\h \\r </w:instrText>' +
            '<w:fldChar w:fldCharType="separate"/><w:t>1.2</w:t><w:fldChar w:fldCharType="end"/><w:t xml:space="preserve"> two.</w:t></w:r>',
        ),
      },
    );
  });

  test("keeps it in a paragraph the revision adds, beside hyphen elements", async () => {
    await expectRoundTrip(
      {
        body:
          paragraph(run("First stays.")) +
          paragraph(
            run("Under ") +
              reference(1, "1.2") +
              run(" and ") +
              reference(2, "3.4") +
              run(" the party pays."),
          ) +
          paragraph(run("End stays.")),
      },
      {
        body:
          paragraph(run("First stays.")) +
          paragraph(
            `<w:bookmarkStart w:id="5" w:name="_Ref9"/><w:r>${LANG}<w:lastRenderedPageBreak/><w:t>Company ID 12</w:t><w:noBreakHyphen/><w:t xml:space="preserve">34 here </w:t></w:r><w:bookmarkEnd w:id="5"/>`,
            '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>',
          ) +
          paragraph(
            run("Under ") +
              reference(1, "1.2", " (") +
              GRAMMAR_START +
              run("or clause") +
              GRAMMAR_END +
              reference(2, "3.4") +
              run(") the party pays."),
          ) +
          paragraph(
            `<w:r>${LANG}<w:t>Re</w:t></w:r><w:r>${LANG}<w:noBreakHyphen/></w:r><w:proofErr w:type="spellStart"/><w:r>${LANG}<w:t>entry clause</w:t></w:r><w:proofErr w:type="spellEnd"/>`,
          ) +
          paragraph(run("Per ") + reference(3, "5.6", " (as noted)")) +
          paragraph(run("End stays.")),
      },
    );
  });
});

const GUARANTEE =
  "any guarantee, indemnity or similar assurance against loss given by a member of the Group";
const ACCEPTANCE =
  "any amount raised by acceptance under any acceptance credit facility or dematerialised equivalent";
const RECEIVABLES =
  "any receivables sold or discounted other than on a non-recourse basis meeting the requirements";

describe("list paragraphs whose indentation comes from their numbering", () => {
  test("a moved paragraph taking over a kept mark records only what that one states", async () => {
    await expectRoundTrip(
      {
        body: definitionsTable([
          listParagraph(2, `${GUARANTEE}, as in Part 1;`) +
            listParagraph(1, `${RECEIVABLES}, as in Part 3;`),
          listParagraph(2, `${ACCEPTANCE}, as in Part 1;`) +
            listParagraph(3, `${RECEIVABLES}, as in Part 2;`),
        ]),
      },
      {
        body: definitionsTable([
          listParagraph(2, `as in Part 1, ${GUARANTEE};`) +
            listParagraph(1, `${RECEIVABLES}, as in Part 3;`),
          listParagraph(3, `${RECEIVABLES}, as in Part 2;`) +
            listParagraph(2, `${ACCEPTANCE}, as in Part 1;`),
        ]),
      },
    );
  });

  test("a cell's last paragraph moved away hands over only what the one before states", async () => {
    await expectRoundTrip(
      {
        body: definitionsTable([
          listParagraph(2, `${GUARANTEE}, as in Part 1;`) +
            listParagraph(3, `${ACCEPTANCE}, as in Part 2;`),
          listParagraph(1, `${RECEIVABLES}, as in Part 1;`),
        ]),
      },
      {
        body: definitionsTable([
          listParagraph(3, `as in Part 2, ${ACCEPTANCE};`, 120) +
            listParagraph(2, `${GUARANTEE}, as in Part 1;`),
          listParagraph(1, `${RECEIVABLES}, as in Part 1;`),
        ]),
      },
    );
  });

  test("a cell's last paragraph removed takes the new properties of the one before", async () => {
    await expectRoundTrip(
      {
        body: definitionsTable([
          listParagraph(2, `${GUARANTEE}, as in Part 1;`),
          listParagraph(3, `${ACCEPTANCE}, as in Part 1;`) +
            listParagraph(1, `${RECEIVABLES}, as in Part 2;`),
        ]),
      },
      {
        body: definitionsTable([
          listParagraph(2, `${GUARANTEE}, as in Part 1;`),
          listParagraph(3, `as in Part 1, ${ACCEPTANCE};`, 120),
        ]),
      },
    );
  });
});

describe("list paragraphs alone in their cell", () => {
  const alone = (cells: readonly string[]) =>
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="6000"/></w:tblGrid>' +
    cells
      .map(
        (cell, index) =>
          `<w:tr><w:tc>${paragraph(run(`Term ${String(index)}`))}</w:tc><w:tc>${cell}</w:tc></w:tr>`,
      )
      .join("") +
    "</w:tbl><w:p/>";
  const emptyListParagraph = paragraph(
    "",
    '<w:pStyle w:val="Level2"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr><w:spacing w:after="60"/>',
  );

  test("keep their own properties when the revision empties them", async () => {
    await expectRoundTrip(
      {
        body: alone([
          listParagraph(2, GUARANTEE),
          listParagraph(2, RECEIVABLES),
        ]),
      },
      { body: alone([emptyListParagraph, listParagraph(2, RECEIVABLES)]) },
    );
  });
});

describe("range boundaries the revision has where the base has none", () => {
  const rows = [
    paragraph(run("Defined one.")),
    paragraph(run("Defined two.")) + paragraph(run("And more.")),
  ];
  const table = (cells: readonly string[]) =>
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="6000"/></w:tblGrid>' +
    cells
      .map(
        (cell, index) =>
          `<w:tr><w:tc>${paragraph(run(`Term ${String(index)}`))}</w:tc><w:tc>${cell}</w:tc></w:tr>`,
      )
      .join("") +
    "</w:tbl>";
  const BOOKMARK_START = '<w:bookmarkStart w:id="1" w:name="_Ref1"/>';
  const BOOKMARK_END = '<w:bookmarkEnd w:id="1"/>';
  const COMMENT_START = '<w:commentRangeStart w:id="0"/>';
  const COMMENT_END = '<w:commentRangeEnd w:id="0"/>';
  const COMMENT_REFERENCE = '<w:r><w:commentReference w:id="0"/></w:r>';
  const comments = { 0: "Check." };

  test("a bookmark before a cell's first paragraph leaves the paragraphs where they are", async () => {
    await expectRoundTrip(
      { body: table(rows) + paragraph(run("End one.")) },
      {
        body:
          table([
            BOOKMARK_START + (rows[0] ?? "") + BOOKMARK_END,
            rows[1] ?? "",
          ]) + paragraph(run("End two.")),
      },
    );
  });

  test("a comment range in the body leaves the section structure as it is", async () => {
    await expectRoundTrip(
      {
        body:
          paragraph(run("Intro one.")) + table(rows) + paragraph(run("End.")),
        comments,
      },
      {
        body:
          paragraph(run("Intro two.")) +
          COMMENT_START +
          table(rows) +
          COMMENT_END +
          paragraph(run("End.") + COMMENT_REFERENCE),
        comments,
      },
    );
  });

  test("a comment range starting in a cell leaves the paragraphs where they are", async () => {
    await expectRoundTrip(
      { body: table(rows) + paragraph(run("End one.")), comments },
      {
        body:
          table([
            COMMENT_START +
              paragraph(run("Defined one.") + COMMENT_END + COMMENT_REFERENCE),
            rows[1] ?? "",
          ]) + paragraph(run("End two.")),
        comments,
      },
    );
  });
});

describe("a cell that loses its last paragraphs", () => {
  test.each([
    ["the kept one empty", "", `${ACCEPTANCE}.`],
    ["the last one empty", `${ACCEPTANCE}.`, ""],
    ["both empty", "", ""],
  ] as const)(
    "gives the kept one its own properties, %s",
    async (_, kept, last) => {
      const before = listParagraph(1, `${GUARANTEE};`, 120);
      const keptParagraph = listParagraph(3, kept, 120);
      const { skipped } = await expectRoundTrip(
        {
          body: definitionsTable([
            before + keptParagraph + listParagraph(1, last),
          ]),
        },
        { body: definitionsTable([before + keptParagraph]) },
      );
      expect(skipped).toEqual([]);
    },
  );

  test("as its last one moves out while the kept one changes its properties", async () => {
    const { skipped } = await expectRoundTrip(
      {
        body: definitionsTable([
          listParagraph(2, `${GUARANTEE};`),
          listParagraph(3, `${ACCEPTANCE};`) +
            listParagraph(1, `${RECEIVABLES};`),
        ]),
      },
      {
        body: definitionsTable([
          listParagraph(1, `${RECEIVABLES};`) +
            listParagraph(2, `${GUARANTEE};`),
          listParagraph(3, `${ACCEPTANCE};`, 120),
        ]),
      },
    );
    expect(skipped).toEqual([]);
  });

  test("beside a block moved in front of another new one", async () => {
    const { skipped } = await expectRoundTrip(
      {
        body:
          listParagraph(3, `${ACCEPTANCE};`) +
          listParagraph(1, `${RECEIVABLES};`) +
          paragraph(run("End stays.")),
      },
      {
        body:
          listParagraph(1, `${RECEIVABLES};`) +
          listParagraph(2, "a paragraph the revision adds here;", 120) +
          listParagraph(3, `${ACCEPTANCE};`) +
          paragraph(run("End stays.")),
      },
    );
    expect(skipped).toEqual([]);
  });
});
