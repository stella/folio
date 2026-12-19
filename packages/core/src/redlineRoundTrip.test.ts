/**
 * A redline of two versions of a long agreement resolves to each version.
 *
 * Each case is a shape that made a redline unverified, or lost content when
 * accepted: a row the revision adds carrying a comment, a bookmark end after
 * its cell's last paragraph, or a reference to a note the revision adds; notes
 * the revision renumbers by adding one before them; a section break that
 * moves to a neighbouring paragraph, is added to or removed from a paragraph
 * that keeps its text, beside a field the comparison restores; paragraphs
 * cells gain, several in one redline, each staying in its own row; a note
 * reference a cell's kept paragraph gains as the cell loses its last one;
 * paragraphs removed whole before a table, or before one the revision removes
 * too; a section break on a paragraph that moves, splits or goes with the
 * table after it; a table of contents whose first or last entry, which holds
 * the field's opening or closing character, the revision removes or adds
 * beside, with linked page numbers that change; a row whose definition
 * the revision rewrites whole; hyphens and symbols written as their own
 * elements in text the comparison inserts; notes the revision adds, kept in
 * its order; and edits beside a page break inside a paragraph.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "./ai-edits/headless";
import { generateRedlineDocx } from "./redline";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_NS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const run = (text: string, bold = false): string =>
  `<w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (inner: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const table = (rows: readonly string[]): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  rows.join("") +
  "</w:tbl>";
const noteReference = (id: number): string =>
  `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const commented = (id: number, text: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${run(text)}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const FIELD =
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> REF _Ref9 \\r \\h </w:instrText></w:r>' +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("9.1")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const SECTION =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:type w:val="nextPage"/></w:sectPr>';

type Package = {
  body: string;
  notes?: Readonly<Record<number, string>>;
  comments?: Readonly<Record<number, string>>;
};

const build = async ({
  body,
  notes = {},
  comments,
}: Package): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="${CT}.styles+xml"/>` +
      `<Override PartName="/word/footnotes.xml" ContentType="${CT}.footnotes+xml"/>` +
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
      `<Relationship Id="rId2" Type="${REL}/footnotes" Target="footnotes.xml"/>` +
      (comments
        ? `<Relationship Id="rId3" Type="${REL}/comments" Target="comments.xml"/>`
        : "") +
      "</Relationships>",
  );
  zip.set(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}">` +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
      "</w:styles>",
  );
  zip.set(
    "word/footnotes.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W_NS}">` +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
      Object.entries(notes)
        .map(
          ([id, text]) =>
            `<w:footnote w:id="${id}"><w:p><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>${run(` ${text}`)}</w:p></w:footnote>`,
        )
        .join("") +
      "</w:footnotes>",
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
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>` +
      body +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>',
  );
  return (await zip.generate({ compression: "store" })).slice().buffer;
};

const partText = async (buffer: ArrayBuffer, part: string): Promise<string> => {
  const entry = (await ZipArchive.read(buffer)).entry(part);
  if (!entry) throw new Error(`expected ${part}`);
  return await entry.text();
};

const TABLE = /<w:tbl[ >][\s\S]*?<\/w:tbl>/g;
const ROW = /<w:tr[ >][\s\S]*?<\/w:tr>/g;
const TEXT = /<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g;
const textOf = (xml: string): string =>
  [...xml.matchAll(TEXT)].map(([, text]) => text).join("");

/** Every table as its rows' text, and the text outside tables. */
const shapeOf = (xml: string) => ({
  tables: (xml.match(TABLE) ?? []).map((tableXml) =>
    (tableXml.match(ROW) ?? []).map(textOf),
  ),
  body: textOf(xml.replace(TABLE, "")),
  noteReferences: [...xml.matchAll(/<w:footnoteReference w:id="(\d+)"/g)]
    .length,
});

const resolvedBuffer = async (
  buffer: ArrayBuffer,
  action: "accept" | "reject",
): Promise<ArrayBuffer> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
  if (action === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  return await reviewer.toBuffer();
};

/** The note each reference of the main document names, by its text, in order. */
const referencedNoteTexts = async (buffer: ArrayBuffer): Promise<string[]> => {
  const notes = new Map(
    [
      ...(await partText(buffer, "word/footnotes.xml")).matchAll(
        /<w:footnote (?:[^>]*\s)?w:id="(\d+)"[^>]*>([\s\S]*?)<\/w:footnote>/g,
      ),
    ].map(([, id, xml]) => [id, textOf(xml ?? "").trim()]),
  );
  return [
    ...(await partText(buffer, "word/document.xml")).matchAll(
      /<w:footnoteReference w:id="(\d+)"/g,
    ),
  ].map(([, id]) => notes.get(id ?? "") ?? "(missing)");
};

/** Redline the pair and check both resolutions, structure and text. */
const expectRoundTrip = async (base: Package, revised: Package) => {
  const baseBuffer = await build(base);
  const revisedBuffer = await build(revised);
  const result = await generateRedlineDocx(baseBuffer, revisedBuffer, {
    timestamp: "2026-01-01T00:00:00Z",
  });
  expect(result.verification).toEqual({ status: "verified" });
  expect(result.skipped).toEqual([]);
  expect(result.unprocessedStories).toEqual([]);
  const accepted = await resolvedBuffer(result.buffer, "accept");
  const rejected = await resolvedBuffer(result.buffer, "reject");
  expect(shapeOf(await partText(accepted, "word/document.xml"))).toEqual(
    shapeOf(await partText(revisedBuffer, "word/document.xml")),
  );
  expect(shapeOf(await partText(rejected, "word/document.xml"))).toEqual(
    shapeOf(await partText(baseBuffer, "word/document.xml")),
  );
  expect(await referencedNoteTexts(accepted)).toEqual(
    await referencedNoteTexts(revisedBuffer),
  );
  expect(await referencedNoteTexts(rejected)).toEqual(
    await referencedNoteTexts(baseBuffer),
  );
  return result;
};

const ROWS = 30;
const definition = (index: number, extra = "", term = `Term ${index}`) =>
  "<w:tr>" +
  cell(`<w:p>${run(term, true)}</w:p>`) +
  cell(
    `<w:p>${run(`means the matter described in item ${index}.`)}${extra}</w:p>`,
  ) +
  "</w:tr>";
const definitions = (rows: readonly string[]): string =>
  `<w:p>${run("Definitions")}</w:p>${table(rows)}<w:p>${run("After the table.")}</w:p>`;
const rowsWith = (rowsAt: (index: number) => string[]): string[] =>
  Array.from({ length: ROWS }, (_, index) => rowsAt(index)).flat();

describe("a redline of a long agreement resolves to each version", () => {
  test("a row the revision adds keeps a comment it carries", async () => {
    await expectRoundTrip(
      { body: definitions(rowsWith((index) => [definition(index)])) },
      {
        body: definitions(
          rowsWith((index) => [
            definition(index),
            ...(index === 15
              ? [
                  `<w:tr>${cell(`<w:p>${run("New term", true)}</w:p>`)}${cell(`<w:p>${commented(0, "means a new thing.")}</w:p>`)}</w:tr>`,
                ]
              : []),
          ]),
        ),
        comments: { 0: "Check this." },
      },
    );
  });

  test("a row the revision adds keeps a cell that ends with a bookmark end", async () => {
    await expectRoundTrip(
      { body: definitions(rowsWith((index) => [definition(index)])) },
      {
        body: definitions(
          rowsWith((index) => [
            definition(index),
            ...(index === 15
              ? [
                  `<w:tr>${cell(`<w:p><w:bookmarkStart w:id="7" w:name="_Ref7"/>${run("New term", true)}</w:p><w:bookmarkEnd w:id="7"/>`)}${cell(`<w:p>${run("means a new thing.")}</w:p>`)}</w:tr>`,
                ]
              : []),
          ]),
        ),
      },
    );
  });

  test("a note the revision adds before others, which renumbers them, is paired by note", async () => {
    const result = await expectRoundTrip(
      {
        body: `<w:p>${run("One.")}${noteReference(1)}</w:p><w:p>${run("Two.")}</w:p><w:p>${run("Three.")}${noteReference(2)}</w:p>`,
        notes: { 1: "First note.", 2: "Second note." },
      },
      {
        body: `<w:p>${run("One.")}${noteReference(1)}</w:p><w:p>${run("Two.")}${noteReference(2)}</w:p><w:p>${run("Three.")}${noteReference(3)}</w:p>`,
        notes: {
          1: "First note.",
          2: "Added note.",
          3: "Second note, amended.",
        },
      },
    );
    // The amended note is the old second note edited, not a new one.
    const notes = await partText(result.buffer, "word/footnotes.xml");
    expect(notes).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>)[\s\S])*amended/);
  });

  test("a row the revision adds keeps its reference to a note the revision adds", async () => {
    // The rows holding a reference, by note id: row 10 the first note, row 20
    // the second, which the revision renumbers past the note it adds.
    const noteRow = (
      index: number,
      notes: Readonly<Record<number, number>>,
    ) => {
      const id = notes[index];
      return id === undefined ? "" : noteReference(id);
    };
    const result = await expectRoundTrip(
      {
        body: definitions(
          rowsWith((index) => [
            definition(index, noteRow(index, { 10: 1, 20: 2 })),
          ]),
        ),
        notes: { 1: "Note A.", 2: "Note B." },
      },
      {
        body: definitions(
          rowsWith((index) => [
            definition(index, noteRow(index, { 10: 1, 20: 3 })),
            ...(index === 15
              ? [definition(100, noteReference(2), "New term")]
              : []),
          ]),
        ),
        notes: { 1: "Note A.", 2: "Note added.", 3: "Note B." },
      },
    );
    // The added row is a tracked row insertion holding the reference.
    const redline = await partText(result.buffer, "word/document.xml");
    const added =
      /<w:tr[ >](?:(?!<\/w:tr>)[\s\S])*New term(?:(?!<\/w:tr>)[\s\S])*<\/w:tr>/.exec(
        redline,
      )?.[0];
    expect(added).toMatch(/<w:trPr><w:ins /);
    expect(added).toContain("<w:footnoteReference ");
  });

  test.each([
    ["moves to the next paragraph", 1, 2],
    ["is removed from a paragraph that stays", 1, undefined],
    ["is added to a paragraph that stays", undefined, 1],
  ] as const)(
    "a section break that %s, beside a field",
    async (_, baseAt, revisedAt) => {
      const body = (at: number | undefined) =>
        `<w:p>${run("Zero ")}${FIELD}</w:p>` +
        ["One.", "Two.", "Three.", "Four."]
          .map(
            (text, index) =>
              `<w:p>${index === at ? `<w:pPr>${SECTION}</w:pPr>` : ""}${run(text)}</w:p>`,
          )
          .join("");
      await expectRoundTrip({ body: body(baseAt) }, { body: body(revisedAt) });
    },
  );

  test("paragraphs cells gain stay in their own cells, rows added and removed around them", async () => {
    const sub = (index: number, letter: string) =>
      `<w:p>${run(`(${letter}) the limb ${letter} of item ${index};`)}</w:p>`;
    const row = (index: number, second: string, first = `Term ${index}`) =>
      "<w:tr>" +
      cell(`<w:p>${run(first, true)}</w:p>`) +
      cell(second) +
      "</w:tr>";
    const lead = (index: number) =>
      `<w:p>${run(`means the matter described in item ${index}.`)}</w:p>`;
    await expectRoundTrip(
      {
        body: definitions(
          rowsWith((index) => [
            row(index, lead(index) + (index === 8 ? sub(index, "a") : "")),
          ]),
        ),
      },
      {
        body: definitions(
          rowsWith((index) => {
            if (index === 12) return [];
            // A limb added at the end, at the start, between two, and in
            // neighbouring rows that read alike.
            let second = lead(index);
            if (index === 3 || index === 4) second += sub(index, "a");
            if (index === 8) second += sub(index, "b") + sub(index, "a");
            if (index === 20) second = sub(index, "z") + second;
            const added = index === 15 ? [row(100, lead(100), "New term")] : [];
            return [row(index, second), ...added];
          }),
        ),
      },
    );
  });

  test("a note reference a cell's kept paragraph gains as the cell loses its last paragraph", async () => {
    const cover = (first: string, second: string) =>
      table([
        "<w:tr>" +
          cell(`<w:p>${run("Party One Ltd")}${first}</w:p>${second}`) +
          cell(`<w:p>${run("as seller")}</w:p>`) +
          "</w:tr>",
      ]);
    await expectRoundTrip(
      {
        body:
          cover("", `<w:p>${run("Registered office")}</w:p>`) +
          `<w:p>${run("Later.")}${noteReference(1)}</w:p>`,
        notes: { 1: "Note A." },
      },
      {
        body:
          cover(noteReference(1), "") +
          `<w:p>${run("Later.")}${noteReference(2)}</w:p>`,
        notes: { 1: "Note added.", 2: "Note A." },
      },
    );
  });

  test.each([
    ["the table after them goes too", true],
    ["the table after them stays", false],
  ] as const)(
    "paragraphs removed whole before a table, where %s",
    async (_, tableGoes) => {
      const inner = table([
        `<w:tr>${cell(`<w:p>${run("Cell one.")}</w:p>`)}${cell(`<w:p>${run("Cell two.")}</w:p>`)}</w:tr>`,
      ]);
      const opening = `<w:p>${FIELD}${run(" opens the clause.")}</w:p>`;
      const removed =
        `<w:p><w:bookmarkStart w:id="5" w:name="_Ref5"/>${run("Removed one.")}<w:bookmarkEnd w:id="5"/></w:p>` +
        `<w:p>${run("Removed two.")}</w:p>`;
      await expectRoundTrip(
        { body: `<w:p>${run("Lead.")}</w:p>${removed}${inner}${opening}` },
        {
          body:
            `<w:p>${run("Lead.")}</w:p>` +
            (tableGoes ? "" : inner) +
            opening.replace("opens", "now opens"),
        },
      );
    },
  );

  test.each([
    ["moves past the next paragraph", "move"],
    ["is split, the break on its second half", "split"],
    ["goes with the table after it", "table"],
  ] as const)("a paragraph that ends a section %s", async (_, shape) => {
    const ends = (text: string) =>
      `<w:p><w:pPr>${SECTION}</w:pPr>${run(text)}</w:p>`;
    const plain = (text: string) => `<w:p>${run(text)}</w:p>`;
    const sentence =
      "The seller shall deliver the shares on the completion date.";
    const inner = table([
      `<w:tr>${cell(plain("Cell one."))}${cell(plain("Cell two."))}</w:tr>`,
    ]);
    const cases = {
      move: [
        plain("Lead.") + ends(sentence) + plain("Next heading") + plain("End."),
        plain("Lead.") + plain("Next heading") + ends(sentence) + plain("End."),
      ],
      split: [
        plain("1.1 The term means the price warranty relevant to any notice.") +
          plain("End."),
        plain("1.1 The term means the price") +
          ends("warranty relevant to any notice.") +
          plain("End."),
      ],
      table: [
        plain("Lead.") + ends("Heading") + inner + plain("End."),
        plain("Lead.") + plain("End."),
      ],
    } as const;
    const [base, revised] = cases[shape];
    await expectRoundTrip({ body: base }, { body: revised });
  });

  describe("a table of contents at the start of the document", () => {
    const tab = "<w:r><w:tab/></w:r>";
    const character = (type: string) =>
      `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const instruction = (text: string) =>
      `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
    type Entry = readonly [title: string, page: string, anchor: string];
    const entry = ([title, page, anchor]: Entry) =>
      `<w:hyperlink w:anchor="${anchor}" w:history="1">${run(title)}${tab}` +
      `${character("begin")}${instruction(` PAGEREF ${anchor} \\h `)}` +
      `${character("separate")}${run(page)}${character("end")}</w:hyperlink>`;
    /** The field opens in the first entry and closes after the last. */
    const contents = (entries: readonly Entry[], closing: "inline" | "own") =>
      `<w:p>${run("CONTENTS")}</w:p>` +
      entries
        .map(
          (item, index) =>
            "<w:p>" +
            (index === 0
              ? character("begin") +
                instruction(' TOC \\o "1-3" \\h ') +
                character("separate")
              : "") +
            entry(item) +
            (closing === "inline" && index === entries.length - 1
              ? character("end")
              : "") +
            "</w:p>",
        )
        .join("") +
      (closing === "own" ? `<w:p>${character("end")}</w:p>` : "") +
      '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
      `<w:p>${run("1. Definitions")}</w:p>`;
    /**
     * Each paragraph's field characters, tabs and text, in order, each with
     * the link it sits in: adjacent links to one place read as one.
     */
    const fieldShape = (xml: string) =>
      (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map((paragraph) => {
        let link = "-";
        const tokens: string[] = [];
        for (const match of paragraph.matchAll(
          /<w:hyperlink w:anchor="([^"]*)"[^>]*>|<\/w:hyperlink>|w:fldCharType="(\w+)"|<w:(instrText)\b|<w:(tab)\/>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g,
        )) {
          const [whole, anchor, ...token] = match;
          if (anchor !== undefined) link = anchor;
          else if (whole === "</w:hyperlink>") link = "-";
          else
            tokens.push(`${link}:${token.find((part) => part !== undefined)}`);
        }
        return tokens.join(" ");
      });
    const expectFieldShapes = async (
      result: { buffer: ArrayBuffer },
      base: Package,
      revised: Package,
    ) => {
      for (const [action, expected] of [
        ["accept", revised],
        ["reject", base],
      ] as const)
        expect(
          fieldShape(
            await partText(
              await resolvedBuffer(result.buffer, action),
              "word/document.xml",
            ),
          ),
        ).toEqual(
          fieldShape(
            await partText(await build(expected), "word/document.xml"),
          ),
        );
    };
    const one: Entry = ["Article 1 Definitions", "2", "_Toc1"];
    const two: Entry = ["Article 2 Loan", "4", "_Toc2"];
    const three: Entry = ["Article 3 Security", "6", "_Toc3"];

    test.each([
      ["its first entry is removed", [one, two, three], [two, three]],
      ["an entry is added before its first", [two, three], [one, two, three]],
      ["its last entry is removed", [one, two, three], [one, two]],
      ["an entry is added after its last", [one, two], [one, two, three]],
      [
        "an entry is added in the middle and later entries renumber",
        [one, three],
        [
          one,
          ["Article 2 Fees", "4", "_Toc9"],
          ["Article 3 Security", "7", "_Toc3"],
        ],
      ],
    ] as const)("%s", async (_, before, after) => {
      for (const closing of ["inline", "own"] as const) {
        const base = { body: contents(before, closing) };
        const revised = { body: contents(after, closing) };
        await expectFieldShapes(
          await expectRoundTrip(base, revised),
          base,
          revised,
        );
      }
    });

    test("an entry's page number changes inside its link", async () => {
      const base = { body: contents([one, two], "own") };
      const revised = {
        body: contents([["Article 1 Definitions", "3", "_Toc1"], two], "own"),
      };
      await expectFieldShapes(
        await expectRoundTrip(base, revised),
        base,
        revised,
      );
    });
  });

  test("a last row whose every definition paragraph the revision rewrites", async () => {
    const row = (term: string, paragraphs: readonly string[]) =>
      "<w:tr>" +
      cell(`<w:p>${run(term, true)}</w:p>`) +
      cell(paragraphs.map((text) => `<w:p>${run(text)}</w:p>`).join("")) +
      "</w:tr>";
    // The term reads alike, so it pairs; no paragraph of the definition does.
    await expectRoundTrip(
      {
        body: definitions([
          row("Term 18", [
            "means the date the amount falls due.",
            "(a) the payment;",
          ]),
          row("Term 19", [
            "means account payment means amount the payment in clause 19.",
            "(a) lender security borrower the;",
            "(b) facility account date interest.",
          ]),
        ]),
      },
      {
        body: definitions([
          row("Term 18", [
            "means the date the amount falls due.",
            "(a) the payment;",
          ]),
          row("Term 35", [
            "means account service account charge date lender in clause 35.",
            "(a) the service interest account;",
            "(b) charge lender payment facility.",
            "(c) facility the relevant relevant account;",
          ]),
        ]),
      },
    );
  });

  describe("elements that read as one character", () => {
    const hyphened = (before: string, element: string, after: string) =>
      `<w:r><w:t xml:space="preserve">${before}</w:t><w:${element}/><w:t xml:space="preserve">${after}</w:t></w:r>`;
    const elements = (xml: string, name: string): number =>
      (xml.match(new RegExp(`<w:${name}\\b`, "g")) ?? []).length;
    /** Each element and carrier count of the accepted package, against the revision's. */
    const expectElements = async (
      base: Package,
      revised: Package,
      names: readonly string[],
    ) => {
      const result = await expectRoundTrip(base, revised);
      const accepted = await partText(
        await resolvedBuffer(result.buffer, "accept"),
        "word/document.xml",
      );
      const rejected = await partText(
        await resolvedBuffer(result.buffer, "reject"),
        "word/document.xml",
      );
      const target = await partText(await build(revised), "word/document.xml");
      const source = await partText(await build(base), "word/document.xml");
      for (const name of names) {
        expect(elements(accepted, name)).toBe(elements(target, name));
        expect(elements(rejected, name)).toBe(elements(source, name));
      }
      const carriers = (xml: string) =>
        (textOf(xml).match(/[\u00AD\u2011]/gu) ?? []).length;
      expect(carriers(accepted)).toBe(carriers(target));
      expect(carriers(rejected)).toBe(carriers(source));
    };

    test("an inserted non-breaking or soft hyphen stays an element", async () => {
      await expectElements(
        { body: `<w:p>${run("Company ID 12-34 one.")}</w:p>` },
        {
          body:
            `<w:p>${hyphened("Company ID 12", "noBreakHyphen", "34 one.")}</w:p>` +
            `<w:p>${hyphened("A new para", "softHyphen", "graph.")}</w:p>`,
        },
        ["noBreakHyphen", "softHyphen"],
      );
    });

    test("a kept hyphen the revision writes the other way round", async () => {
      await expectElements(
        {
          body:
            `<w:p>${run("Company ID 12\u201134 one.")}</w:p>` +
            `<w:p>${hyphened("Other ID 56", "noBreakHyphen", "78 two.")}</w:p>`,
        },
        {
          body:
            `<w:p>${hyphened("Company ID 12", "noBreakHyphen", "34 one.")}</w:p>` +
            `<w:p>${run("Other ID 56\u201178 two.")}</w:p>`,
        },
        ["noBreakHyphen"],
      );
    });

    test.each([
      ["Wingdings", "F0A8"],
      ["Wingdings 2", "F0A3"],
    ])(
      "preserves %s %s in an inserted paragraph or cell",
      async (font, char) => {
        const symbol = `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`;
        await expectElements(
          { body: definitions([definition(1)]) },
          {
            body:
              definitions([definition(1, `${symbol}${run(" option")}`)]) +
              `<w:p>${run("Tick ")}${symbol}${run(" here.")}</w:p>` +
              `<w:p><w:hyperlink w:anchor="box">${run("See ")}${symbol}${run(" box")}</w:hyperlink></w:p>`,
          },
          ["sym"],
        );
      },
    );
  });

  test("notes the revision adds keep its order in the notes part", async () => {
    const withNotes = (labels: readonly number[]): Package => ({
      body: labels
        .map(
          (label, index) =>
            `<w:p>${run(`Clause ${label} says something.`)}${noteReference(index + 1)}</w:p>`,
        )
        .join(""),
      notes: Object.fromEntries(
        labels.map((label, index) => [index + 1, `Note on clause ${label}.`]),
      ),
    });
    const base = withNotes([1, 2, 3, 4, 5]);
    const revised = withNotes([7, 1, 2, 8, 3, 4, 5, 9]);
    const result = await expectRoundTrip(base, revised);
    const partOrder = async (buffer: ArrayBuffer) =>
      [
        ...(await partText(buffer, "word/footnotes.xml")).matchAll(
          /<w:footnote (?:[^>]*\s)?w:id="(\d+)"[^>]*>([\s\S]*?)<\/w:footnote>/g,
        ),
      ].map(([, , xml]) => textOf(xml ?? "").trim());
    expect(
      await partOrder(await resolvedBuffer(result.buffer, "accept")),
    ).toEqual(await partOrder(await build(revised)));
    expect(
      await partOrder(await resolvedBuffer(result.buffer, "reject")),
    ).toEqual(await partOrder(await build(base)));
  });

  test("edits beside a page break inside a paragraph", async () => {
    const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
    const paragraph = (...stretches: string[]) =>
      `<w:p>${stretches.map((text) => run(text)).join(pageBreak)}</w:p>`;
    await expectRoundTrip(
      {
        body:
          paragraph("Alpha one ", "Beta") +
          paragraph("Gamma ", "Delta one") +
          paragraph("A one ", "B one ", "C one") +
          definitions([
            `<w:tr>${cell(paragraph("Term ", "1"))}${cell(paragraph("means one ", "thing."))}</w:tr>`,
          ]),
      },
      {
        body:
          paragraph("Alpha two ", "Beta") +
          paragraph("Gamma ", "Delta two") +
          paragraph("A two ", "B one ", "C two") +
          definitions([
            `<w:tr>${cell(paragraph("Term ", "1"))}${cell(paragraph("means two ", "things."))}</w:tr>`,
          ]),
      },
    );
  });

  test("text after a paragraph's closing page break is reported, not planned as a range", async () => {
    const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
    const base = {
      body: `<w:p>${run("a")}${pageBreak}${run("b")}${pageBreak}</w:p><w:p>${run("End.")}</w:p>`,
    };
    const revised = {
      body: `<w:p>${run("a")}${pageBreak}${run("b")}${pageBreak}${run("c")}</w:p><w:p>${run("End.")}</w:p>`,
    };
    const baseBuffer = await build(base);
    const result = await generateRedlineDocx(baseBuffer, await build(revised), {
      timestamp: "2026-01-01T00:00:00Z",
    });
    expect(result.verification.status).toBe("unverified");
    expect(
      shapeOf(
        await partText(
          await resolvedBuffer(result.buffer, "reject"),
          "word/document.xml",
        ),
      ),
    ).toEqual(shapeOf(await partText(baseBuffer, "word/document.xml")));
  });
});
