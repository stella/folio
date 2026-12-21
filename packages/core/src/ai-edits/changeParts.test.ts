/**
 * The change list across the parts of a document: every part listed in the
 * order of the parts, each change naming its own, a decision made in that
 * part, and an id more than one part holds refused with each of them named.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  buildRawPackage,
  type RawPart,
  SECTION,
} from "../__tests__/documentShapes";
import {
  FolioChangeIdInSeveralPartsError,
  FolioDocxReviewer,
} from "./headless";
import { FOLIO_BODY_PART, type FolioReviewChange } from "./read";

const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const BY = `w:author="Reviewer" w:date="2026-01-01T00:00:00Z"`;

let nextParaId = 0x100;
/** A paragraph with an id of its own, as a saved paragraph has. */
const paragraph = (inner: string) => {
  nextParaId += 1;
  const paraId = nextParaId.toString(16).toUpperCase().padStart(8, "0");
  return `<w:p xmlns:w14="${W14}" w14:paraId="${paraId}">${inner}</w:p>`;
};
const run = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const struck = (text: string) =>
  `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r>`;
const record = (name: string, id: number, inner = "") =>
  `<w:${name} w:id="${id}" ${BY}>${inner}</w:${name}>`;
const inserted = (id: number, text: string) => record("ins", id, run(text));
const deleted = (id: number, text: string) => record("del", id, struck(text));

const HEADER = {
  type: "story",
  story: { type: "header", relationshipId: "rIdH" },
} as const;
const FOOTER = {
  type: "story",
  story: { type: "footer", relationshipId: "rIdR" },
} as const;
const FOOTNOTE = {
  type: "story",
  story: { type: "footnote", noteId: 1 },
} as const;
const ENDNOTE = {
  type: "story",
  story: { type: "endnote", noteId: 1 },
} as const;
const STYLES = { type: "styles" } as const;

type Stories = {
  body: string;
  header: string;
  footer: string;
  footnote: string;
  endnote: string;
  style?: string;
  signed?: boolean;
  /** Parts besides the stories and the styles. */
  parts?: readonly RawPart[];
};

const separators = (kind: "footnote" | "endnote") =>
  `<w:${kind} w:type="separator" w:id="-1">${paragraph("<w:r><w:separator/></w:r>")}</w:${kind}>` +
  `<w:${kind} w:type="continuationSeparator" w:id="0">${paragraph("<w:r><w:continuationSeparator/></w:r>")}</w:${kind}>`;

const build = async ({
  body,
  header,
  footer,
  footnote,
  endnote,
  style = "",
  signed = false,
  parts = [],
}: Stories): Promise<ArrayBuffer> => {
  const bytes = await buildRawPackage({
    body:
      paragraph(
        run("Start") +
          `<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r>`,
      ) +
      body +
      paragraph(run("End")) +
      SECTION(
        `<w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdR"/>`,
      ),
    styles:
      `<w:styles xmlns:w="${WML}"><w:style w:type="paragraph" w:styleId="Normal">` +
      `<w:name w:val="Normal"/>${style}</w:style></w:styles>`,
    parts: [
      {
        path: "word/header1.xml",
        contentType: `${WML_CT}.header+xml`,
        relationshipType: "header",
        relationshipId: "rIdH",
        body: `<w:hdr xmlns:w="${WML}">${header}</w:hdr>`,
      },
      {
        path: "word/footer1.xml",
        contentType: `${WML_CT}.footer+xml`,
        relationshipType: "footer",
        relationshipId: "rIdR",
        body: `<w:ftr xmlns:w="${WML}">${footer}</w:ftr>`,
      },
      {
        path: "word/footnotes.xml",
        contentType: `${WML_CT}.footnotes+xml`,
        relationshipType: "footnotes",
        relationshipId: "rIdF",
        body: `<w:footnotes xmlns:w="${WML}">${separators("footnote")}<w:footnote w:id="1">${footnote}</w:footnote></w:footnotes>`,
      },
      {
        path: "word/endnotes.xml",
        contentType: `${WML_CT}.endnotes+xml`,
        relationshipType: "endnotes",
        relationshipId: "rIdE",
        body: `<w:endnotes xmlns:w="${WML}">${separators("endnote")}<w:endnote w:id="1">${endnote}</w:endnote></w:endnotes>`,
      },
      ...parts,
      ...(signed
        ? [
            { path: "_xmlsignatures/origin.sigs", body: "" },
            {
              path: "_xmlsignatures/sig1.xml",
              body: '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>',
            },
          ]
        : []),
    ],
  });
  return bytes.slice().buffer;
};

const EVERY_PART: Stories = {
  body: paragraph(inserted(1, "Body new")),
  header: paragraph(run("Head ") + inserted(2, "added")),
  footer: paragraph(run("Foot ") + deleted(3, "removed")),
  footnote: paragraph(run("Note ") + inserted(4, "added")),
  endnote: paragraph(run("End note ") + deleted(5, "removed")),
  style: `<w:rPr><w:b/>${record("rPrChange", 6, "<w:rPr/>")}</w:rPr>`,
};

const placesOf = (changes: readonly FolioReviewChange[]) =>
  changes.map(({ id, type, part }) => ({ id, type, part }));

const statedIn = async (saved: ArrayBuffer, path: string): Promise<string> =>
  (await (await ZipArchive.read(saved)).entry(path)?.text()) ?? "";

describe("the change list across parts", () => {
  test("lists every part in the order of the parts, each change naming its own", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build(EVERY_PART),
    );
    expect(placesOf(reviewer.getChanges())).toEqual([
      { id: 1, type: "insertion", part: FOLIO_BODY_PART },
      { id: 2, type: "insertion", part: HEADER },
      { id: 3, type: "deletion", part: FOOTER },
      { id: 4, type: "insertion", part: FOOTNOTE },
      { id: 5, type: "deletion", part: ENDNOTE },
      { id: 6, type: "unsupported", part: STYLES },
    ]);
  });

  test("decides a change in its own part, named by the change or by its id", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build(EVERY_PART),
    );
    const header = reviewer.getChanges().find(({ id }) => id === 2);
    if (header === undefined) throw new Error("the header change is listed");
    expect(reviewer.acceptChange(header)).toBe(true);
    expect(reviewer.rejectChange(4)).toBe(true);
    expect(reviewer.acceptChange(3)).toBe(true);

    const saved = await reviewer.toBuffer();
    const reopened = await FolioDocxReviewer.fromBuffer(saved);
    for (const document of [reviewer, reopened])
      expect(document.getChanges().map(({ id }) => id)).toEqual([1, 5, 6]);
    expect(await statedIn(saved, "word/header1.xml")).toContain("added");
    expect(await statedIn(saved, "word/footer1.xml")).not.toContain("removed");
    const notes = await statedIn(saved, "word/footnotes.xml");
    expect(notes).toContain("Note ");
    expect(notes).not.toContain("added");
  });

  test("reverses another author's change in its own part as a tracked change", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build(EVERY_PART),
      {
        author: "Editor",
      },
    );
    const footer = reviewer.getChanges().find(({ id }) => id === 3);
    if (footer === undefined) throw new Error("the footer change is listed");
    expect(reviewer.rejectChange(footer, { mode: "tracked" })).toBe(true);
    const inFooter = reviewer
      .getChanges()
      .filter(
        ({ part }) => part.type === "story" && part.story.type === "footer",
      );
    expect(inFooter.map(({ author }) => author)).toContain("Editor");
    expect(
      reviewer
        .getChanges()
        .filter(
          ({ part }) => part.type === "story" && part.story.type === "main",
        ),
    ).toHaveLength(1);
  });

  test("refuses an id two parts hold, naming both, and decides the change itself", async () => {
    // A signed package keeps its ids as written. Records the model holds
    // never share one (a session refuses such a package), so the second
    // holder is a record no decision reaches.
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        body: paragraph(inserted(7, "Body new")),
        style: `<w:rPr><w:b/>${record("rPrChange", 7, "<w:rPr/>")}</w:rPr>`,
        signed: true,
      }),
    );
    const before = placesOf(reviewer.getChanges());
    expect(before.filter(({ id }) => id === 7).map(({ part }) => part)).toEqual(
      [FOLIO_BODY_PART, STYLES],
    );
    let refusal: unknown;
    try {
      reviewer.acceptChange(7);
    } catch (error) {
      refusal = error;
    }
    expect(refusal).toBeInstanceOf(FolioChangeIdInSeveralPartsError);
    if (!(refusal instanceof FolioChangeIdInSeveralPartsError))
      throw new Error("a refusal naming both parts");
    expect(refusal.parts).toEqual([FOLIO_BODY_PART, STYLES]);
    expect(refusal.message).toContain("the body and the styles");
    expect(() => reviewer.rejectChanges([7], { mode: "tracked" })).toThrow(
      FolioChangeIdInSeveralPartsError,
    );
    expect(placesOf(reviewer.getChanges())).toEqual(before);

    const body = reviewer
      .getChanges()
      .find(({ id, type }) => id === 7 && type === "insertion");
    if (body === undefined) throw new Error("the body change is listed");
    expect(reviewer.acceptChange(body)).toBe(true);
    expect(
      placesOf(reviewer.getChanges()).filter(({ id }) => id === 7),
    ).toEqual([{ id: 7, type: "unsupported", part: STYLES }]);
  });
});

describe("changes in a part that is no story", () => {
  const numbering: RawPart = {
    path: "word/numbering.xml",
    contentType: `${WML_CT}.numbering+xml`,
    relationshipType: "numbering",
    relationshipId: "rIdN",
    body:
      `<w:numbering xmlns:w="${WML}"><w:abstractNum w:abstractNumId="4"><w:lvl w:ilvl="0">` +
      `<w:numFmt w:val="decimal"/><w:pPr><w:ind w:left="720"/>${record("pPrChange", 21, "<w:pPr/>")}</w:pPr>` +
      `</w:lvl></w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="4"/>` +
      `<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:rPr><w:b/>${record("rPrChange", 22, "<w:rPr/>")}</w:rPr></w:lvl></w:lvlOverride>` +
      `</w:num></w:numbering>`,
  };
  const comments: RawPart = {
    path: "word/comments.xml",
    contentType: `${WML_CT}.comments+xml`,
    relationshipType: "comments",
    relationshipId: "rIdC",
    body: `<w:comments xmlns:w="${WML}"><w:comment w:id="30" ${BY}>${paragraph(run("Note ") + inserted(23, "added"))}</w:comment></w:comments>`,
  };
  const glossary: RawPart = {
    path: "word/glossary/document.xml",
    contentType: `${WML_CT}.document.glossary+xml`,
    relationshipType: "glossaryDocument",
    relationshipId: "rIdG",
    body: `<w:glossaryDocument xmlns:w="${WML}"><w:docParts><w:docPart><w:docPartBody>${paragraph(inserted(24, "entry"))}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`,
  };
  const commentedBody = paragraph(
    `<w:commentRangeStart w:id="30"/>${run("Commented")}<w:commentRangeEnd w:id="30"/><w:r><w:commentReference w:id="30"/></w:r>`,
  );

  test("lists the numbering by definition, a comment by its id and any other part by its path, after the stories", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        body: EVERY_PART.body + commentedBody,
        parts: [numbering, comments, glossary],
      }),
    );
    expect(placesOf(reviewer.getChanges()).slice(5)).toEqual([
      { id: 23, type: "unsupported", part: { type: "comment", commentId: 30 } },
      {
        id: 21,
        type: "unsupported",
        part: {
          type: "numbering",
          definition: { type: "abstract", abstractNumId: 4 },
        },
      },
      {
        id: 22,
        type: "unsupported",
        part: { type: "numbering", definition: { type: "instance", numId: 3 } },
      },
      { id: 6, type: "unsupported", part: STYLES },
      {
        id: 24,
        type: "unsupported",
        part: { type: "package", path: "word/glossary/document.xml" },
      },
    ]);
    const { skipped } = reviewer.acceptAll();
    expect(skipped.map(({ id }) => id)).toEqual([23, 21, 22, 6, 24]);
    const saved = await reviewer.toBuffer();
    expect(await statedIn(saved, "word/numbering.xml")).toContain('w:id="21"');
    expect(await statedIn(saved, "word/comments.xml")).toContain('w:id="23"');
  });

  const commentsHolding = (inner: string) => ({
    ...comments,
    body: `<w:comments xmlns:w="${WML}">${inner}</w:comments>`,
  });
  const range = (id: number) =>
    `<w:customXmlInsRangeStart w:id="${String(id)}" ${BY}/><w:customXmlInsRangeEnd w:id="${String(id)}"/>`;
  const partsOf = (reviewer: FolioDocxReviewer, id: number) =>
    reviewer
      .getChanges()
      .filter((change) => change.id === id)
      .map(({ part }) => part);

  test("lists a comment's custom XML range whose number a range of the body holds", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        // Every other record is modelled, so only the range can send the list
        // to the package; the body's reader keeps it as its custom XML
        // block's record.
        style: "",
        body:
          EVERY_PART.body +
          `<w:customXmlInsRangeStart w:id="40" ${BY}/>` +
          `<w:customXml w:element="clause" w:uri="urn:folio:test">${paragraph(run("Clause"))}</w:customXml>` +
          `<w:customXmlInsRangeEnd w:id="40"/>` +
          commentedBody,
        parts: [
          commentsHolding(
            `<w:comment w:id="30" ${BY}>${paragraph(run("Note"))}${range(40)}${paragraph(run("More"))}</w:comment>`,
          ),
        ],
      }),
    );
    expect(partsOf(reviewer, 40)).toContainEqual({
      type: "comment",
      commentId: 30,
    });
  });

  test("lists a record a part's list holds between its entries under the part's path", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        body: EVERY_PART.body + commentedBody,
        parts: [
          commentsHolding(
            `${range(41)}<w:comment w:id="30" ${BY}>${paragraph(run("Note"))}</w:comment>`,
          ),
        ],
      }),
    );
    expect(partsOf(reviewer, 41)).toEqual([
      { type: "package", path: "word/comments.xml" },
    ]);
  });

  test("lists the record of a comment entry without an id under the part's path", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        body: EVERY_PART.body + commentedBody,
        parts: [
          commentsHolding(
            `<w:comment ${BY}>${paragraph(inserted(42, "unnamed"))}</w:comment>` +
              `<w:comment w:id="30" ${BY}>${paragraph(run("Note"))}</w:comment>`,
          ),
        ],
      }),
    );
    expect(partsOf(reviewer, 42)).toEqual([
      { type: "package", path: "word/comments.xml" },
    ]);
  });

  test("lists the record of the comment numbered 0 under that comment", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        body:
          EVERY_PART.body +
          paragraph(
            `<w:commentRangeStart w:id="0"/>${run("Commented")}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`,
          ),
        parts: [
          commentsHolding(
            `<w:comment w:id="0" ${BY}>${paragraph(run("Note ") + inserted(43, "added"))}</w:comment>`,
          ),
        ],
      }),
    );
    expect(partsOf(reviewer, 43)).toEqual([{ type: "comment", commentId: 0 }]);
  });

  test("stops listing a comment's change once the comment is gone", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        body: EVERY_PART.body + commentedBody,
        parts: [comments],
      }),
    );
    expect(reviewer.getChanges().some(({ id }) => id === 23)).toBe(true);
    expect(reviewer.deleteComments({ ids: [30] }).deleted).toEqual([30]);
    expect(reviewer.getChanges().some(({ id }) => id === 23)).toBe(false);
  });
});

describe("changes no decision reaches, in a part other than the body", () => {
  test("lists a header's record held in kept markup under the header", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        header: paragraph(
          `<m:oMath xmlns:m="${MATH}">${record("del", 8, "<m:r><m:t>y</m:t></m:r>")}</m:oMath>${run(" holds")}`,
        ),
      }),
    );
    expect(
      placesOf(reviewer.getChanges()).filter(({ id }) => id === 8),
    ).toEqual([{ id: 8, type: "unsupported", part: HEADER }]);
  });

  test("ties a record outside every paragraph to the top-level block it stands in", async () => {
    const cell = (paraId: string, text: string) =>
      `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>` +
      `<w:p xmlns:w14="${W14}" w14:paraId="${paraId}">${run(text)}</w:p></w:tc>`;
    const table =
      `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr>` +
      `<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
      `<w:tr>${cell("0000C001", "First")}${cell("0000C002", "Second")}</w:tr>` +
      `<w:customXmlInsRangeStart w:id="10" ${BY}/><w:customXmlInsRangeEnd w:id="10"/>` +
      `<w:tr>${cell("0000C003", "Third")}${cell("0000C004", "Fourth")}</w:tr></w:tbl>`;
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({ ...EVERY_PART, body: table + paragraph(run("After")) }),
    );
    expect(
      placesOf(reviewer.getChanges()).filter(({ id }) => id === 10),
    ).toEqual([{ id: 10, type: "unsupported", part: FOLIO_BODY_PART }]);
    // An edit inside the table has the save write it anew: the record is
    // listed exactly while a save still writes it.
    const edited = reviewer.applyOperations(
      [
        {
          id: "edit",
          type: "replaceInBlock",
          blockId: "0000C001",
          find: "First",
          replace: "Changed",
        },
      ],
      { undefinedReferences: "refuse", mode: "direct" },
    );
    expect(edited.skipped).toEqual([]);
    const saved = await reviewer.toBuffer();
    const stated = (await statedIn(saved, "word/document.xml")).includes(
      'customXmlInsRangeStart w:id="10"',
    );
    const reopened = await FolioDocxReviewer.fromBuffer(saved);
    for (const document of [reviewer, reopened])
      expect(document.getChanges().some(({ id }) => id === 10)).toBe(stated);
  });

  // A range start's id is an annotation id, so a revision can hold the same
  // number in its own space.
  const rangeBetween = (id: number) =>
    `<w:customXmlInsRangeStart w:id="${id}" ${BY}/><w:customXmlInsRangeEnd w:id="${id}"/>`;

  test("lists a custom XML range whose number a revision of another part holds", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        footnote:
          paragraph(run("Note")) + rangeBetween(1) + paragraph(run("After")),
        style: "",
      }),
    );
    expect(
      placesOf(reviewer.getChanges()).filter(({ id }) => id === 1),
    ).toEqual([
      { id: 1, type: "insertion", part: FOLIO_BODY_PART },
      { id: 1, type: "unsupported", part: FOOTNOTE },
    ]);
    expect(() => reviewer.acceptChange(1)).toThrow(
      FolioChangeIdInSeveralPartsError,
    );
  });

  test("lists a custom XML range whose number a revision of its own part holds", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        footnote:
          paragraph(run("Note ") + inserted(4, "added")) +
          rangeBetween(4) +
          paragraph(run("After")),
      }),
    );
    expect(
      placesOf(reviewer.getChanges()).filter(({ id }) => id === 4),
    ).toEqual([
      { id: 4, type: "insertion", part: FOOTNOTE },
      { id: 4, type: "unsupported", part: FOOTNOTE },
    ]);
  });

  test("lists a note's custom XML range its reader did not keep, and never mints its id", async () => {
    // The ids in use are 1 to 6, so the lowest free id is the range's.
    const range = 7;
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        footnote:
          paragraph(run("Note")) +
          `<w:customXmlInsRangeStart w:id="${range}" ${BY}/><w:customXmlInsRangeEnd w:id="${range}"/>` +
          paragraph(run("After")),
      }),
    );
    expect(
      placesOf(reviewer.getChanges()).filter(({ id }) => id === range),
    ).toEqual([{ id: range, type: "unsupported", part: FOOTNOTE }]);
    const end = reviewer.getContent().find(({ text }) => text === "End");
    if (end === undefined) throw new Error("the last paragraph is read");
    const edited = reviewer.applyOperations(
      [
        {
          id: "edit",
          type: "replaceInBlock",
          blockId: end.id,
          find: "End",
          replace: "Finish",
        },
      ],
      { undefinedReferences: "refuse", mode: "tracked-changes" },
    );
    expect(edited.skipped).toEqual([]);
    const minted = reviewer
      .getChanges()
      .filter(({ id }) => id > 6 && id !== range);
    expect(minted.length).toBeGreaterThan(0);
    expect(
      placesOf(reviewer.getChanges()).filter(({ id }) => id === range),
    ).toEqual([{ id: range, type: "unsupported", part: FOOTNOTE }]);
  });

  test("lists a header's record only its source states under the header", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build({
        ...EVERY_PART,
        header: paragraph(run("Head") + record("ins", 9)),
      }),
    );
    expect(
      placesOf(reviewer.getChanges()).filter(({ id }) => id === 9),
    ).toEqual([{ id: 9, type: "unsupported", part: HEADER }]);
  });
});
