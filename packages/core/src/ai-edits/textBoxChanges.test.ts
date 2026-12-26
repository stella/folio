/**
 * A text box is written twice, as a drawing and as the older picture that
 * restates it, each tracked change in it under an id for each copy. The
 * change list names the change once, wherever the box stands.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  buildRawPackage,
  type RawPart,
  SECTION,
} from "../__tests__/documentShapes";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { FolioDocxReviewer } from "./headless";

const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const WP =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const BY = `w:author="Author" w:date="2026-01-01T00:00:00Z"`;
const BOX = "10000001";
const RECORDS = /<w:(?:ins|del|rPrChange|pPrChange)[ >]/u;

const run = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (paraId: string, inner: string) =>
  `<w:p xmlns:w14="${W14}" w14:paraId="${paraId}">${inner}</w:p>`;
const inserted = (id: number, text: string) =>
  `<w:ins w:id="${String(id)}" ${BY}>${run(text)}</w:ins>`;

const extent = 'cx="1828800" cy="457200"';
const drawing = (content: string) =>
  `<w:drawing><wp:inline xmlns:wp="${WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent ${extent}/><wp:docPr id="1" name="Box"/>` +
  `<a:graphic xmlns:a="${A}"><a:graphicData uri="${WPS}"><wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr txBox="1"/>` +
  `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
  `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;
const picture = (content: string) =>
  `<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="Box" style="width:144pt;height:36pt"><v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict>`;

type Copies = { choice?: string; fallback: string };
const box = ({ choice, fallback }: Copies) =>
  `<w:r><mc:AlternateContent xmlns:mc="${MC}">${choice === undefined ? "" : `<mc:Choice xmlns:wps="${WPS}" Requires="wps">${drawing(paragraph(BOX, choice))}</mc:Choice>`}` +
  `<mc:Fallback>${picture(paragraph(BOX, fallback))}</mc:Fallback></mc:AlternateContent></w:r>`;

const HOST = "10000002";
const hosted = (copies: Copies) =>
  paragraph(HOST, `${run("Before ")}${box(copies)}`);

const PLACES = {
  body: { type: "main" },
  "table cell": { type: "main" },
  header: { type: "header", relationshipId: "rIdS" },
  footer: { type: "footer", relationshipId: "rIdS" },
  footnote: { type: "footnote", noteId: 1 },
  endnote: { type: "endnote", noteId: 1 },
} as const;
type Place = keyof typeof PLACES;
const PLACE_NAMES = [
  "body",
  "table cell",
  "header",
  "footer",
  "footnote",
  "endnote",
] as const satisfies readonly Place[];

const build = async (place: Place, content: string): Promise<ArrayBuffer> => {
  const start = paragraph("10000003", run("Start"));
  let body = start;
  let section = "";
  const parts: RawPart[] = [];
  switch (place) {
    case "body":
      body += content;
      break;
    case "table cell":
      body += `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>${paragraph("10000004", "")}`;
      break;
    case "header":
    case "footer": {
      const root = place === "header" ? "hdr" : "ftr";
      section = `<w:${place}Reference w:type="default" r:id="rIdS"/>`;
      parts.push({
        path: `word/${place}1.xml`,
        contentType: `${WML_CT}.${place}+xml`,
        relationshipType: place,
        relationshipId: "rIdS",
        body: `<w:${root} xmlns:w="${WML}">${content}</w:${root}>`,
      });
      break;
    }
    case "footnote":
    case "endnote":
      body = paragraph(
        "10000003",
        `${run("Start")}<w:r><w:${place}Reference w:id="1"/></w:r>`,
      );
      parts.push({
        path: `word/${place}s.xml`,
        contentType: `${WML_CT}.${place}s+xml`,
        relationshipType: `${place}s`,
        relationshipId: "rIdS",
        body: `<w:${place}s xmlns:w="${WML}"><w:${place} w:id="1">${content}</w:${place}></w:${place}s>`,
      });
      break;
    default:
      place satisfies never;
  }
  const bytes = await buildRawPackage({
    body: body + SECTION(section),
    styles: `<w:styles xmlns:w="${WML}"/>`,
    parts,
  });
  return bytes.slice().buffer;
};

const listed = (reviewer: FolioDocxReviewer) =>
  reviewer
    .getChanges()
    .map(({ type, blockId, text, part }) => ({ type, blockId, text, part }));

/** The markup of every text box a package holds, both copies. */
const boxesOf = async (saved: ArrayBuffer): Promise<string[]> => {
  const zip = await ZipArchive.read(saved);
  const found: string[] = [];
  for (const entry of zip.entries()) {
    if (!/^word\/[^/]+\.xml$/u.test(entry.path)) continue;
    // oxlint-disable-next-line no-await-in-loop -- one small part at a time
    const xml = await entry.text();
    found.push(
      ...(xml.match(/<w:txbxContent[ >].*?<\/w:txbxContent>/gsu) ?? []),
    );
  }
  return found;
};

const EDITS = {
  "a replacement": {
    type: "replaceInBlock",
    blockId: BOX,
    find: "beta",
    replace: "gamma",
  },
  "a paragraph after": { type: "insertAfterBlock", blockId: BOX, text: "New" },
  "the paragraph replaced": {
    type: "replaceBlock",
    blockId: BOX,
    text: "Other words",
  },
} as const;

describe("a tracked change in a text box", () => {
  test.each(
    PLACE_NAMES.flatMap((place) =>
      (
        [
          "a replacement",
          "a paragraph after",
          "the paragraph replaced",
        ] as const
      ).map((edit) => [edit, place] as const),
    ),
  )("%s in the %s is listed once after a save", async (edit, place) => {
    const text = run("alpha beta");
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build(place, hosted({ choice: text, fallback: text })),
    );
    const story = PLACES[place];
    const { applied } = reviewer.applyDocumentOperationsToStory({
      story,
      snapshot: reviewer.snapshotStory(story) ?? panic("Expected the story."),
      batch: {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [{ id: "edit", ...EDITS[edit] }],
      },
      undefinedReferences: "refuse",
    });
    expect(applied).toHaveLength(1);
    const saved = await reviewer.toBuffer();
    const copies = await boxesOf(saved);
    expect(copies).toHaveLength(2);
    for (const copy of copies) expect(copy).toMatch(RECORDS);

    const reopened = await FolioDocxReviewer.fromBuffer(saved);
    expect(listed(reopened)).toEqual(listed(reviewer));
    expect(reopened.acceptAll().skipped).toEqual([]);
    const accepted = await boxesOf(await reopened.toBuffer());
    expect(accepted).toHaveLength(2);
    for (const copy of accepted) expect(copy).not.toMatch(RECORDS);
  });

  test.each(PLACE_NAMES)(
    "opened in the %s is listed once, whatever ids its copies have",
    async (place) => {
      for (const ids of [
        [5, 5],
        [5, 8],
      ] as const) {
        const [choice, fallback] = ids.map((id) => inserted(id, "added"));
        // oxlint-disable-next-line no-await-in-loop -- two small packages
        const reviewer = await FolioDocxReviewer.fromBuffer(
          // oxlint-disable-next-line no-await-in-loop -- two small packages
          await build(
            place,
            hosted({ choice: choice ?? "", fallback: fallback ?? "" }),
          ),
        );
        expect(listed(reviewer)).toMatchObject([
          { type: "insertion", blockId: BOX, text: "added" },
        ]);
      }
    },
  );

  test("only in a picture with no drawing beside it is listed", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build("body", hosted({ fallback: inserted(5, "added") })),
    );
    expect(reviewer.getChanges().map(({ id }) => id)).toEqual([5]);
  });
});

const unsupportedIn = (reviewer: FolioDocxReviewer) =>
  reviewer
    .getChanges()
    .filter(({ type }) => type === "unsupported")
    .map(({ id, author }) => ({ id, author }));

const differing = {
  "beside a drawing without changes": {
    choice: run("added"),
    fallback: inserted(8, "added"),
    author: "Author",
  },
  "with other text": {
    choice: inserted(5, "added"),
    fallback: inserted(8, "other"),
    author: "Author",
  },
  "with other text under the same id": {
    choice: inserted(8, "added"),
    fallback: inserted(8, "other"),
    author: "Author",
  },
  "by another author": {
    choice: inserted(5, "added"),
    fallback: inserted(8, "added").replace("Author", "Somebody"),
    author: "Somebody",
  },
  "once more than the drawing": {
    choice: inserted(5, "added"),
    fallback: inserted(7, "added") + inserted(8, "added"),
    author: "Author",
  },
} as const;
const DIFFERENCES = Object.entries(differing);

describe("a tracked change only the picture of a text box states", () => {
  test.each(DIFFERENCES)(
    "%s, is listed after opening and after a save",
    async (_name, { choice, fallback, author }) => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await build("body", hosted({ choice, fallback })),
      );
      expect(unsupportedIn(reviewer)).toEqual([{ id: 8, author }]);
      const reopened = await FolioDocxReviewer.fromBuffer(
        await reviewer.toBuffer(),
      );
      expect(unsupportedIn(reopened)).toHaveLength(1);
    },
  );

  // A decision in the drawing writes both copies anew; with none there the
  // picture keeps its change, and the list keeps naming it.
  test.each(
    DIFFERENCES.flatMap(([name, copies]) =>
      (["acceptAll", "rejectAll"] as const).map(
        (decide) => [name, decide, copies] as const,
      ),
    ),
  )(
    "%s, is listed after %s exactly while it is written",
    async (_name, decide, { choice, fallback }) => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await build("body", hosted({ choice, fallback })),
      );
      reviewer[decide]();
      const saved = await reviewer.toBuffer();
      const kept = (await boxesOf(saved)).filter((copy) =>
        RECORDS.test(copy),
      ).length;
      expect(kept).toBe(choice.includes("<w:ins") ? 0 : 1);
      expect(unsupportedIn(reviewer)).toHaveLength(kept);
      const reopened = await FolioDocxReviewer.fromBuffer(saved);
      expect(unsupportedIn(reopened)).toHaveLength(kept);
    },
  );

  test.each([
    ["nothing folio reads", '<x:shape xmlns:x="urn:example:shape"/>'],
    [
      "the same change in markup folio does not read",
      `<x:shape xmlns:x="urn:example:shape">${inserted(5, "added")}</x:shape>`,
    ],
  ])("is listed once beside a choice that holds %s", async (_name, held) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await build(
        "body",
        paragraph(
          HOST,
          `${run("Before ")}<w:r><mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:x="urn:example:shape" Requires="x">${held}</mc:Choice>` +
            `<mc:Fallback>${picture(paragraph(BOX, inserted(8, "added")))}</mc:Fallback></mc:AlternateContent></w:r>`,
        ),
      ),
    );
    expect(reviewer.getChanges()).toHaveLength(1);
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    expect(reopened.getChanges()).toHaveLength(1);
  });
});
