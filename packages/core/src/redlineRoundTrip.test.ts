/**
 * A redline of two versions of a long agreement resolves to each version.
 *
 * Each case is a shape that made a redline unverified, or lost content when
 * accepted: a row the revision adds carrying a comment, a bookmark end after
 * its cell's last paragraph, or a reference to a note the revision adds; notes
 * the revision renumbers by adding one before them; and a section break that
 * moves to a neighbouring paragraph, is added to or removed from a paragraph
 * that keeps its text, beside a field the comparison restores.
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
});
