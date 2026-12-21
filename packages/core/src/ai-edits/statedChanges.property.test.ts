/**
 * The change list against what the file states. Wherever a tracked change
 * stands, a plain save keeps it, the list shows it, and once every change is
 * decided the list, the skipped changes, the saved file and the reopened
 * document name the same ones. The file's records are counted in its XML, so
 * a place the reader does not know fails here instead of reading as nothing.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { CHANGE_PART_PATH } from "../docx/changeParts";
import { FolioDocxReviewer } from "./headless";

const BY = `w:author="Reviewer" w:date="2026-01-01T00:00:00Z"`;
const record = (name: string, id: number, inner = "") =>
  `<w:${name} w:id="${id}" ${BY}>${inner}</w:${name}>`;
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const struck = (text: string) => `<w:r><w:delText>${text}</w:delText></w:r>`;
const paragraph = (inner: string, properties = "") =>
  `<w:p>${properties === "" ? "" : `<w:pPr>${properties}</w:pPr>`}${inner}</w:p>`;

const WIDTH = `<w:tblW w:w="4000" w:type="dxa"/>`;
const GRID = `<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>`;
type TableMarkup = {
  table?: string;
  grid?: string;
  exceptions?: string;
  row?: string;
  cell?: string;
};
const cell = (properties: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr>${paragraph(run("Cell"))}</w:tc>`;
const table = ({
  table: own = "",
  grid = "",
  exceptions = "",
  row = "",
  cell: first = "",
}: TableMarkup) =>
  `<w:tbl><w:tblPr>${WIDTH}${own}</w:tblPr><w:tblGrid>${GRID}${grid}</w:tblGrid>` +
  `<w:tr>${exceptions}${row === "" ? "" : `<w:trPr>${row}</w:trPr>`}${cell(first)}${cell("")}</w:tr>` +
  `<w:tr>${cell("")}${cell("")}</w:tr></w:tbl>${paragraph(run("After"))}`;

const field = (end: string) =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> LISTNUM </w:instrText></w:r>` +
  `<w:r><w:fldChar w:fldCharType="end">${end}</w:fldChar></w:r>`;
const equation = (inner: string) =>
  `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r>${inner}<m:t>x</m:t></m:r></m:oMath>`;
const link = (inner: string) =>
  `<w:hyperlink w:anchor="terms">${inner}</w:hyperlink>`;
const pageField = (deleted: boolean) =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
  `<w:r><w:${deleted ? "delInstrText" : "instrText"} xml:space="preserve"> PAGE </w:${deleted ? "delInstrText" : "instrText"}></w:r>` +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${deleted ? struck("1") : run("1")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
/**
 * One change over a link as a save writes it: a piece before the link, one in
 * it and one after, each an element with an id of its own.
 */
const acrossLink = (name: "ins" | "del", id: number) => {
  const text = name === "del" ? struck : run;
  const piece = (at: number, inner: string) =>
    `<w:${name} w:id="${id + at}" ${BY} xmlns:folio="urn:stella:folio:review-history:1" ` +
    `folio:splitResolutionJoins="{&quot;version&quot;:2,&quot;value&quot;:{&quot;piece&quot;:${at},&quot;pieces&quot;:3}}">${inner}</w:${name}>`;
  // An authored paragraph id, as a saved paragraph has, keeps its source.
  const paraId = id.toString(16).toUpperCase().padStart(8, "0");
  return (
    `<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="${paraId}">` +
    `${piece(0, text("Before "))}${link(piece(1, text("linked")))}` +
    `${piece(2, text(" after ") + pageField(name === "del"))}</w:p>`
  );
};
const numbering = (inner: string) =>
  `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>${inner}</w:numPr>`;

const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const level = (inner = "") =>
  `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>${inner}</w:lvl>`;
/** The numbering part, with a definition of its own for each of `levels`. */
const NUMBERING_PART = (levels: readonly string[]) => ({
  path: "word/numbering.xml",
  contentType: `${WML_CT}.numbering+xml`,
  relationshipType: "numbering",
  relationshipId: "rIdNumbering",
  body:
    `<w:numbering xmlns:w="${WML}"><w:abstractNum w:abstractNumId="0">${level()}</w:abstractNum>` +
    levels
      .map(
        (inner, at) =>
          `<w:abstractNum w:abstractNumId="${String(at + 1)}">${level(inner)}</w:abstractNum>`,
      )
      .join("") +
    `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
    levels
      .map(
        (_, at) =>
          `<w:num w:numId="${String(at + 2)}"><w:abstractNumId w:val="${String(at + 1)}"/></w:num>`,
      )
      .join("") +
    `</w:numbering>`,
});
/** The comments part, a comment of its own holding each of `bodies`. */
const COMMENTS_PART = (bodies: readonly string[]) => ({
  path: "word/comments.xml",
  contentType: `${WML_CT}.comments+xml`,
  relationshipType: "comments",
  relationshipId: "rIdComments",
  body:
    `<w:comments xmlns:w="${WML}">` +
    bodies
      .map(
        (inner, at) =>
          `<w:comment w:id="${String(at + 1)}" ${BY}>${paragraph(run("Note ") + inner)}</w:comment>`,
      )
      .join("") +
    `</w:comments>`,
});
/** A paragraph the comment `id` is anchored on. */
const commented = (id: number) =>
  paragraph(
    `<w:commentRangeStart w:id="${String(id)}"/>${run("Commented")}<w:commentRangeEnd w:id="${String(id)}"/>` +
      `<w:r><w:commentReference w:id="${String(id)}"/></w:r>`,
  );

/** What one place adds to the document, given the ids its records take. */
type Place = (
  id: number,
  other: number,
) =>
  | { body: string }
  | { style: string }
  | { numberingLevel: string }
  | { comment: string };

/** The places stating more than one record, with how many they state. */
const RECORDS_OF_PLACE: ReadonlyMap<string, number> = new Map([
  ["move", 2],
  ["mark formatting over an earlier insertion", 2],
  ["earlier numbering, inserted", 2],
]);

const PLACES = {
  insertion: (id) => ({ body: paragraph(record("ins", id, run("New"))) }),
  deletion: (id) => ({ body: paragraph(record("del", id, struck("Old"))) }),
  move: (id, other) => ({
    body:
      paragraph(
        `<w:moveFromRangeStart w:id="${id + 50}" w:name="move${id}" ${BY}/>${record("moveFrom", id, run("Moved"))}<w:moveFromRangeEnd w:id="${id + 50}"/>${run("Left")}`,
      ) +
      paragraph(
        `<w:moveToRangeStart w:id="${id + 51}" w:name="move${id}" ${BY}/>${record("moveTo", other, run("Moved"))}<w:moveToRangeEnd w:id="${id + 51}"/>${run("Right")}`,
      ),
  }),
  "an insertion inside a link": (id) => ({
    body: paragraph(
      run("See ") + link(record("ins", id, run("terms"))) + pageField(false),
    ),
  }),
  "a deletion inside a link": (id) => ({
    body: paragraph(
      run("See ") + link(record("del", id, struck("terms"))) + pageField(false),
    ),
  }),
  "an insertion across a link": (id) => ({
    body: acrossLink("ins", id),
  }),
  "a deletion across a link": (id) => ({
    body: acrossLink("del", id),
  }),
  "run formatting": (id) => ({
    body: paragraph(
      `<w:r><w:rPr><w:b/>${record("rPrChange", id, "<w:rPr/>")}</w:rPr><w:t>Bold</w:t></w:r>`,
    ),
  }),
  "paragraph formatting": (id) => ({
    body: paragraph(
      run("Centred"),
      `<w:jc w:val="center"/>${record("pPrChange", id, "<w:pPr/>")}`,
    ),
  }),
  "inserted mark": (id) => ({
    body:
      paragraph(run("Split"), `<w:rPr>${record("ins", id)}</w:rPr>`) +
      paragraph(run("here")),
  }),
  "deleted mark": (id) => ({
    body:
      paragraph(run("Join"), `<w:rPr>${record("del", id)}</w:rPr>`) +
      paragraph(run("here")),
  }),
  "mark formatting over an earlier insertion": (id, other) => ({
    body:
      paragraph(
        run("Was"),
        `<w:rPr><w:b/>${record("rPrChange", id, `<w:rPr>${record("ins", other)}</w:rPr>`)}</w:rPr>`,
      ) + paragraph(run("added")),
  }),
  "inserted numbering": (id) => ({
    body: paragraph(run("Item"), numbering(record("ins", id))),
  }),
  "changed numbering": (id) => ({
    body: paragraph(
      run("Item"),
      numbering(
        `<w:numberingChange w:id="${id}" ${BY} w:original="%1:1:0:."/>`,
      ),
    ),
  }),
  "earlier numbering, inserted": (id, other) => ({
    body: paragraph(
      run("Item"),
      record(
        "pPrChange",
        id,
        `<w:pPr>${numbering(record("ins", other))}</w:pPr>`,
      ),
    ),
  }),
  "a field's numbering": (id) => ({
    body: paragraph(
      run("See ") +
        field(`<w:numberingChange w:id="${id}" ${BY} w:original="%1:1:0:."/>`),
    ),
  }),
  "an equation's formatting": (id) => ({
    body: paragraph(
      equation(`<w:rPr>${record("ins", id)}<w:i/></w:rPr>`) + run(" holds"),
    ),
  }),
  "an equation's run": (id) => ({
    body: paragraph(
      `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${record("del", id, `<m:r><m:t>y</m:t></m:r>`)}</m:oMath>${run(" holds")}`,
    ),
  }),
  "table formatting": (id) => ({
    body: table({
      table: record("tblPrChange", id, `<w:tblPr>${WIDTH}</w:tblPr>`),
    }),
  }),
  "table grid": (id) => ({
    body: table({
      grid: `<w:tblGridChange w:id="${id}"><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange>`,
    }),
  }),
  "table exceptions": (id) => ({
    body: table({
      exceptions: `<w:tblPrEx>${WIDTH}${record("tblPrExChange", id, "<w:tblPrEx/>")}</w:tblPrEx>`,
    }),
  }),
  "row formatting": (id) => ({
    body: table({
      row: `<w:cantSplit/>${record("trPrChange", id, "<w:trPr/>")}`,
    }),
  }),
  "inserted row": (id) => ({ body: table({ row: record("ins", id) }) }),
  "deleted row": (id) => ({ body: table({ row: record("del", id) }) }),
  "cell formatting": (id) => ({
    body: table({
      cell: `<w:noWrap/>${record("tcPrChange", id, `<w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>`)}`,
    }),
  }),
  "inserted cell": (id) => ({ body: table({ cell: record("cellIns", id) }) }),
  "deleted cell": (id) => ({ body: table({ cell: record("cellDel", id) }) }),
  "section formatting": (id) => ({
    body: paragraph(
      run("Section"),
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>${record("sectPrChange", id, "<w:sectPr/>")}</w:sectPr>`,
    ),
  }),
  "custom XML tags": (id) => ({
    body: paragraph(
      `${run("A")}<w:customXmlInsRangeStart w:id="${id}" ${BY}/><w:customXmlInsRangeEnd w:id="${id}"/>${run("B")}`,
    ),
  }),
  "custom XML tags between blocks": (id) => ({
    body: `<w:customXmlInsRangeStart w:id="${id}" ${BY}/><w:customXmlInsRangeEnd w:id="${id}"/>${paragraph(run("After"))}`,
  }),
  "custom XML tags inside a row": (id) => ({
    body: table({}).replace(
      "</w:tc>",
      `</w:tc><w:customXmlInsRangeStart w:id="${id}" ${BY}/><w:customXmlInsRangeEnd w:id="${id}"/>`,
    ),
  }),
  "custom XML tags between rows": (id) => ({
    body: table({}).replace(
      "</w:tr>",
      `</w:tr><w:customXmlInsRangeStart w:id="${id}" ${BY}/><w:customXmlInsRangeEnd w:id="${id}"/>`,
    ),
  }),
  "an insertion holding nothing": (id) => ({
    body: paragraph(run("Text") + record("ins", id)),
  }),
  "a style's run formatting": (id) => ({
    style: `<w:rPr><w:b/>${record("rPrChange", id, "<w:rPr/>")}</w:rPr>`,
  }),
  "a style's paragraph formatting": (id) => ({
    style: `<w:pPr><w:jc w:val="center"/>${record("pPrChange", id, "<w:pPr/>")}</w:pPr>`,
  }),
  "a numbering level's paragraph formatting": (id) => ({
    numberingLevel: `<w:pPr><w:ind w:left="720"/>${record("pPrChange", id, "<w:pPr/>")}</w:pPr>`,
  }),
  "an insertion in a comment": (id) => ({
    comment: record("ins", id, run("added")),
  }),
} as const satisfies Record<string, Place>;
type PlaceName = keyof typeof PLACES;
// SAFETY: `PLACES` is a literal of this module, so its keys are its names.
const PLACE_NAMES = Object.keys(PLACES) as PlaceName[];
/**
 * The places the model holds. An insertion of nothing stands in the source
 * alone: a save that copies its paragraph keeps it and one that writes the
 * whole body anew does not, so it is stated beside no other change.
 */
const HELD_PLACE_NAMES = PLACE_NAMES.filter(
  (name) => name !== "an insertion holding nothing",
);

/** The stories a place can be put in, beside the body. */
const OTHER_STORIES = ["header", "footer", "footnote"] as const;
type Story = "body" | (typeof OTHER_STORIES)[number];
/**
 * The places a header or a note can hold: a section ends only in the body,
 * and a move is left to the body.
 */
const STORY_PLACE_NAMES = PLACE_NAMES.filter(
  (name) =>
    "body" in PLACES[name](0, 1) &&
    name !== "section formatting" &&
    name !== "move",
);
const HELD_STORY_PLACE_NAMES = HELD_PLACE_NAMES.filter((name) =>
  STORY_PLACE_NAMES.includes(name),
);

const FIRST_ID = 1000;
const ID_STEP = 100;

const HEADER_PART = (inner: string) => ({
  path: "word/header1.xml",
  contentType:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
  relationshipType: "header",
  relationshipId: "rIdHeader",
  body: `<w:hdr xmlns:w="${WML}">${paragraph(run("Head"))}${inner}</w:hdr>`,
});
const FOOTER_PART = (inner: string) => ({
  path: "word/footer1.xml",
  contentType:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
  relationshipType: "footer",
  relationshipId: "rIdFooter",
  body: `<w:ftr xmlns:w="${WML}">${paragraph(run("Foot"))}${inner}</w:ftr>`,
});
const FOOTNOTES_PART = (inner: string) => ({
  path: "word/footnotes.xml",
  contentType:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
  relationshipType: "footnotes",
  relationshipId: "rIdFootnotes",
  body:
    `<w:footnotes xmlns:w="${WML}">` +
    `<w:footnote w:type="separator" w:id="-1">${paragraph("<w:r><w:separator/></w:r>")}</w:footnote>` +
    `<w:footnote w:type="continuationSeparator" w:id="0">${paragraph("<w:r><w:continuationSeparator/></w:r>")}</w:footnote>` +
    `<w:footnote w:id="1">${paragraph(run("Note"))}${inner}</w:footnote></w:footnotes>`,
});

const ownNumber = (at: number): number => FIRST_ID + at * ID_STEP;

/** The places whose record is a custom XML range start, with an annotation id. */
const RANGE_PLACE_NAMES = PLACE_NAMES.filter((name) => {
  const place: Place = PLACES[name];
  const added = place(0, 1);
  return "body" in added && added.body.includes("customXmlInsRangeStart");
});

/**
 * Each range start takes the number of another place's revision, a distinct
 * one while any is left: the two ids stand in different spaces.
 */
const sharedNumbers = (names: readonly PlaceName[]): number[] => {
  const revisions = names.flatMap((name, at) =>
    RANGE_PLACE_NAMES.includes(name) ? [] : [ownNumber(at)],
  );
  return names.map((name, at) =>
    RANGE_PLACE_NAMES.includes(name)
      ? (revisions.shift() ?? ownNumber(at))
      : ownNumber(at),
  );
};

/**
 * A document stating each place, the `at`th in `stories[at]` (the body by
 * default) under `numbers[at]` (a number of its own by default).
 */
const open = async (
  names: readonly PlaceName[],
  stories: readonly Story[] = [],
  numbers: readonly number[] = [],
) => {
  const bodies: Record<Story, string[]> = {
    body: [],
    header: [],
    footer: [],
    footnote: [],
  };
  const styles: string[] = [];
  const levels: string[] = [];
  const comments: string[] = [];
  for (const [at, name] of names.entries()) {
    const id = numbers[at] ?? ownNumber(at);
    const place: Place = PLACES[name];
    const added = place(id, id + 1);
    if ("body" in added) bodies[stories[at] ?? "body"].push(added.body);
    else if ("style" in added)
      styles.push(
        `<w:style w:type="paragraph" w:styleId="S${at}"><w:name w:val="S${at}"/>${added.style}</w:style>`,
      );
    else if ("numberingLevel" in added) levels.push(added.numberingLevel);
    else {
      comments.push(added.comment);
      bodies.body.push(commented(comments.length));
    }
  }
  const bytes = await buildRawPackage({
    body:
      paragraph(run("Start") + `<w:r><w:footnoteReference w:id="1"/></w:r>`) +
      `${bodies.body.join("")}${paragraph(run("End"))}` +
      SECTION(
        `<w:headerReference w:type="default" r:id="rIdHeader"/>` +
          `<w:footerReference w:type="default" r:id="rIdFooter"/>`,
      ),
    styles: `<w:styles xmlns:w="${WML}">${styles.join("")}</w:styles>`,
    parts: [
      NUMBERING_PART(levels),
      HEADER_PART(bodies.header.join("")),
      FOOTER_PART(bodies.footer.join("")),
      FOOTNOTES_PART(bodies.footnote.join("")),
      ...(comments.length > 0 ? [COMMENTS_PART(comments)] : []),
    ],
  });
  return await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
};

const RECORD =
  /<w:(?:ins|del|moveFrom|moveTo|[a-zA-Z]+Change|cell(?:Ins|Del|Merge)|customXml[a-zA-Z]+RangeStart) ([^>]*)>/gu;
const RECORD_ID = /\bw:id="(\d+)"/u;
/**
 * A change a save writes around a link is several elements, each with an id;
 * the pieces after the first are that one change.
 */
const LATER_PIECE = /splitResolutionJoins="[^"]*piece&quot;:[1-9]/u;
const statedIn = async (saved: ArrayBuffer): Promise<number[]> => {
  const zip = await ZipArchive.read(saved);
  // Every part the id census reads, as the change list must.
  const parts = await Promise.all(
    zip
      .paths()
      .filter((path) => CHANGE_PART_PATH.test(path))
      .map(async (path) => (await zip.entry(path)?.text()) ?? ""),
  );
  return parts
    .flatMap((xml) =>
      [...xml.matchAll(RECORD)].flatMap(([, attributes = ""]) => {
        const id = RECORD_ID.exec(attributes)?.[1];
        return id === undefined || LATER_PIECE.test(attributes)
          ? []
          : [Number(id)];
      }),
    )
    .toSorted((left, right) => left - right);
};
const listedIds = (reviewer: FolioDocxReviewer): number[] =>
  reviewer
    .getChanges()
    .map(({ id }) => id)
    .toSorted((left, right) => left - right);

const DECISIONS = ["acceptAll", "rejectAll"] as const;

/** What every document owes once it was asked to decide everything. */
const checkDecidedOn = async (
  reviewer: FolioDocxReviewer,
  decide: (typeof DECISIONS)[number],
) => {
  const { skipped } = reviewer[decide]();
  const left = skipped
    .map(({ id }) => id)
    .toSorted((first, second) => first - second);
  const saved = await reviewer.toBuffer();
  expect(await statedIn(saved)).toEqual(left);
  expect(listedIds(reviewer)).toEqual(left);
  expect(listedIds(await FolioDocxReviewer.fromBuffer(saved))).toEqual(left);
  // Nothing left to decide: asking again changes nothing and says the same.
  expect(reviewer[decide]()).toMatchObject({ resolved: 0, skipped });
};

const checkDecided = async (
  names: readonly PlaceName[],
  decide: (typeof DECISIONS)[number],
  stories: readonly Story[] = [],
) => {
  await checkDecidedOn(await open(names, stories), decide);
};

type Decision = { at: number; accept: boolean };

/** What the list owes after each single decision, saved or not. */
const checkOneByOne = async (
  names: readonly PlaceName[],
  decisions: readonly Decision[],
  stories: readonly Story[] = [],
) => {
  const reviewer = await open(names, stories);
  for (const { at, accept } of decisions) {
    const changes = reviewer.getChanges();
    const change = changes.at(at % Math.max(changes.length, 1));
    if (change === undefined) break;
    const decided = accept
      ? reviewer.acceptChange(change)
      : reviewer.rejectChange(change);
    if (!decided) expect(reviewer.getChanges()).toEqual(changes);
    if (change.type === "unsupported") expect(decided).toBe(false);
  }
  const saved = await reviewer.toBuffer();
  const listed = listedIds(reviewer);
  const stated = await statedIn(saved);
  // A change can have several records and is listed by one of them, so the
  // list names a part of what is stated, and nothing only when that is nothing.
  expect(stated).toEqual(expect.arrayContaining(listed));
  expect(listed.length === 0).toBe(stated.length === 0);
  expect(listedIds(await FolioDocxReviewer.fromBuffer(saved))).toEqual(listed);
};

describe("a tracked change, wherever it stands", () => {
  test.each(PLACE_NAMES)("is listed and kept by a save: %s", async (name) => {
    const reviewer = await open([name]);
    const stated = Array.from(
      { length: RECORDS_OF_PLACE.get(name) ?? 1 },
      (_, at) => FIRST_ID + at,
    );
    expect(await statedIn(await reviewer.toBuffer())).toEqual(stated);
    expect(listedIds(reviewer)).toContain(FIRST_ID);
    expect(stated).toEqual(expect.arrayContaining(listedIds(reviewer)));
  });

  describe.each(DECISIONS)("%s", (decide) => {
    test.each(PLACE_NAMES)("leaves only what it reports: %s", (name) =>
      checkDecided([name], decide),
    );
  });
});

// The model holds no insertion of nothing, so a header the session left as
// it read it is written as the package held it.
test.each(["header", "footer"] as const)(
  "a %s save writes the empty insertion it read",
  async (story) => {
    const reviewer = await open(["an insertion holding nothing"], [story]);
    expect(await statedIn(await reviewer.toBuffer())).toEqual([FIRST_ID]);
  },
);

const partText = async (saved: ArrayBuffer, path: string) =>
  (await (await ZipArchive.read(saved)).entry(path)?.text()) ??
  panic(`Expected ${path}`);

// An edit and its undo leave a part model that is a new object holding what
// was read, so the part matches the one read by content, not by identity.
test.each([
  ["header", "rIdHeader", "word/header1.xml"],
  ["footer", "rIdFooter", "word/footer1.xml"],
] as const)(
  "a %s edited and then undone is written as the package held it",
  async (type, relationshipId, path) => {
    const names = ["an insertion holding nothing"] as const;
    const untouched = await partText(
      await (await open(names, [type])).toBuffer(),
      path,
    );
    const reviewer = await open(names, [type]);
    const story = { type, relationshipId } as const;
    const snapshot =
      reviewer.snapshotStory(story) ?? panic("Expected the story");
    const block =
      snapshot.blocks.find(({ text }) => text.length > 0) ??
      panic("Expected a block with text");
    const result = reviewer.applyDocumentOperationsToStory({
      undefinedReferences: "refuse",
      story,
      snapshot,
      batch: {
        version: 1,
        mode: "direct",
        operations: [
          {
            id: "edit",
            type: "replaceInBlock",
            blockId: block.id,
            find: block.text,
            replace: `${block.text} edited`,
          },
        ],
      },
    });
    expect(result.status).toBe("committed");
    const undoHandle = result.undoHandle ?? panic("Expected an undo handle");
    expect(reviewer.undoDocumentOperations(undoHandle).status).toBe("undone");
    const saved = await reviewer.toBuffer();
    expect(await partText(saved, path)).toBe(untouched);
    expect(await statedIn(saved)).toEqual([FIRST_ID]);
  },
);

// A note holding a decided change is written anew from its model, which
// holds a custom XML range between its blocks as the body's does.
test("a note save writes the custom XML range it read beside a decided change", async () => {
  const reviewer = await open(
    ["custom XML tags between blocks", "deleted cell"],
    ["footnote", "footnote"],
  );
  expect(reviewer.acceptAll().resolved).toBe(1);
  expect(await statedIn(await reviewer.toBuffer())).toEqual([FIRST_ID]);
});

describe.each(OTHER_STORIES)("a tracked change in a %s", (story) => {
  test.each(STORY_PLACE_NAMES)(
    "is listed under its part and kept by a save: %s",
    async (name) => {
      const reviewer = await open([name], [story]);
      const stated = Array.from(
        { length: RECORDS_OF_PLACE.get(name) ?? 1 },
        (_, at) => FIRST_ID + at,
      );
      expect(await statedIn(await reviewer.toBuffer())).toEqual(stated);
      const listed = reviewer.getChanges();
      expect(listed.map(({ id }) => id)).toContain(FIRST_ID);
      expect(stated).toEqual(expect.arrayContaining(listedIds(reviewer)));
      expect(
        listed.map(({ part }) =>
          part.type === "story" ? part.story.type : part.type,
        ),
      ).toEqual(listed.map(() => story));
    },
  );

  describe.each(DECISIONS)("%s", (decide) => {
    test.each(STORY_PLACE_NAMES)("leaves only what it reports: %s", (name) =>
      checkDecided([name], decide, [story]),
    );
  });
});

test.each(["original", "final"] as const)(
  "the %s view lists the changes left in it",
  async (view) => {
    const reviewer = await open([
      "insertion",
      "an equation's formatting",
      "an insertion holding nothing",
    ]);
    const inEquation = FIRST_ID + ID_STEP;
    const holdingNothing = FIRST_ID + 2 * ID_STEP;
    expect(
      reviewer
        .readReviewedStory({ view })
        ?.changes.map(({ id, type }) => [id, type]),
    ).toEqual([[inEquation, "unsupported"]]);
    // Only the source package states the insertion holding nothing, so the
    // reviewer lists it, as it does every change still pending.
    expect(listedIds(reviewer)).toEqual([FIRST_ID, inEquation, holdingNothing]);
  },
);

test("a fork lists what its own save writes", async () => {
  const fork = (
    await open(["insertion", "an insertion holding nothing"])
  ).fork();
  const [insertion] = fork.getChanges();
  expect(insertion !== undefined && fork.acceptChange(insertion)).toBe(true);
  const saved = await fork.toBuffer();
  expect(await statedIn(saved)).toEqual([FIRST_ID + ID_STEP]);
  expect(listedIds(fork)).toEqual([FIRST_ID + ID_STEP]);
});

test("a tracked rejection refuses a change no decision reaches", async () => {
  const reviewer = await open(["insertion", "an equation's formatting"]);
  const before = reviewer.getChanges();
  expect(
    reviewer.rejectChanges([FIRST_ID, FIRST_ID + ID_STEP], { mode: "tracked" }),
  ).toBe(false);
  expect(reviewer.getChanges()).toEqual(before);
});

describe("tracked changes in many places at once", () => {
  const placed = fc.oneof(
    fc.tuple(fc.constantFrom(...HELD_PLACE_NAMES), fc.constant<Story>("body")),
    fc.tuple(
      fc.constantFrom(...HELD_STORY_PLACE_NAMES),
      fc.constantFrom<Story>(...OTHER_STORIES),
    ),
  );

  test(
    "are listed as the file states them after any single decisions",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          fc.array(fc.constantFrom(...HELD_PLACE_NAMES), {
            minLength: 1,
            maxLength: 5,
          }),
          fc.array(fc.record({ at: fc.nat(9), accept: fc.boolean() }), {
            maxLength: 6,
          }),
          (names, decisions) => checkOneByOne(names, decisions),
        ),
        { id: "stated changes stay listed until decided", numRuns: 150 },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "leave only what is reported",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          fc.array(fc.constantFrom(...HELD_PLACE_NAMES), {
            minLength: 1,
            maxLength: 6,
          }),
          fc.constantFrom(...DECISIONS),
          (names, decide) => checkDecided(names, decide),
        ),
        { id: "stated changes are decided or reported", numRuns: 150 },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "are listed in every part as the file states them after any single decisions",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          fc.array(placed, { minLength: 1, maxLength: 5 }),
          fc.array(fc.record({ at: fc.nat(9), accept: fc.boolean() }), {
            maxLength: 6,
          }),
          (places, decisions) =>
            checkOneByOne(
              places.map(([name]) => name),
              decisions,
              places.map(([, story]) => story),
            ),
        ),
        {
          id: "stated changes in every part stay listed until decided",
          numRuns: 100,
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "leave only what is reported when a custom XML range shares a revision's number",
    async () => {
      const range = fc.oneof(
        fc.tuple(
          fc.constantFrom(...RANGE_PLACE_NAMES),
          fc.constant<Story>("body"),
        ),
        fc.tuple(
          fc.constantFrom(
            ...HELD_STORY_PLACE_NAMES.filter((name) =>
              RANGE_PLACE_NAMES.includes(name),
            ),
          ),
          fc.constantFrom<Story>(...OTHER_STORIES),
        ),
      );
      const isRevision = (name: PlaceName) => !RANGE_PLACE_NAMES.includes(name);
      const revision = fc.oneof(
        fc.tuple(
          fc.constantFrom(...HELD_PLACE_NAMES.filter(isRevision)),
          fc.constant<Story>("body"),
        ),
        fc.tuple(
          fc.constantFrom(...HELD_STORY_PLACE_NAMES.filter(isRevision)),
          fc.constantFrom<Story>(...OTHER_STORIES),
        ),
      );
      await assertProperty(
        fc.asyncProperty(
          range,
          fc.array(revision, { minLength: 1, maxLength: 4 }),
          fc.constantFrom(...DECISIONS),
          async (first, rest, decide) => {
            const places = [first, ...rest];
            const names = places.map(([name]) => name);
            const reviewer = await open(
              names,
              places.map(([, story]) => story),
              sharedNumbers(names),
            );
            await checkDecidedOn(reviewer, decide);
          },
        ),
        {
          id: "stated changes sharing a number across id spaces are decided or reported",
          numRuns: 100,
        },
      );
    },
    propertyTestTimeout(30_000),
  );
});
