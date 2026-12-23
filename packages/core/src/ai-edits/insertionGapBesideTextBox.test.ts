/**
 * A text box is drawn in a run of its paragraph, and the editor holds it as a
 * block after that paragraph. The place after the paragraph is after its
 * boxes: a block put there and one put before the next paragraph share a gap,
 * and land in the order the batch names them, in every mode, live, saved and
 * accepted.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { FolioDocxReviewer } from "./headless";

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const CONTENT_TYPES = `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
const ROOT_RELS = `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
const DOCUMENT_RELS = `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'mc:Ignorable="w14"',
].join(" ");

const HOST_ID = "20000001";
const NEXT_ID = "20000009";

const paragraph = (id: string, text: string, runs = "") =>
  `<w:p w14:paraId="${id}" w14:textId="${id}"><w:r><w:t>${text}</w:t></w:r>${runs}</w:p>`;
const box = (index: number) =>
  "<w:r><w:drawing><wp:inline>" +
  `<wp:extent cx="914400" cy="457200"/><wp:docPr id="1${index}" name="Text Box 1${index}"/>` +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
  `<wps:txbx><w:txbxContent>${paragraph(`2000001${index}`, `Box ${index}`)}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
  "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

/** A bookmark that starts between the paragraph and the next one. */
const BOOKMARK_START = '<w:bookmarkStart w:id="40" w:name="Between"/>';
const BOOKMARK_END = '<w:bookmarkEnd w:id="40"/>';

const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${paragraph("20000070", "Cell")}</w:tc></w:tr></w:tbl>`;

const packageWith = async (
  boxes: number,
  follows:
    | "paragraph"
    | "bookmark"
    | "table"
    | "last paragraph"
    | "document end" = "paragraph",
): Promise<ArrayBuffer> => {
  const drawn = Array.from({ length: boxes }, (_, index) => box(index)).join(
    "",
  );
  const next = paragraph(NEXT_ID, "Next");
  const closing = paragraph("20000090", "Closing");
  const following = {
    paragraph: next + closing,
    bookmark: BOOKMARK_START + next + BOOKMARK_END + closing,
    table: TABLE + next + closing,
    "last paragraph": next,
    "document end": "",
  }[follows];
  // A deletion of the last paragraph reaches the one before it.
  const opening =
    follows === "last paragraph" || follows === "document end"
      ? paragraph("20000080", "Opening")
      : "";
  const zip = new ZipArchive();
  zip.set("[Content_Types].xml", CONTENT_TYPES);
  zip.set("_rels/.rels", ROOT_RELS);
  zip.set("word/_rels/document.xml.rels", DOCUMENT_RELS);
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document ${NAMESPACES}><w:body>${opening}${paragraph(HOST_ID, "Host", drawn)}${following}<w:sectPr/></w:body></w:document>`,
  );
  return new Uint8Array(await zip.generate({ compression: "store" })).buffer;
};

const SIDES = {
  beforeHost: { blockId: HOST_ID, after: false },
  afterHost: { blockId: HOST_ID, after: true },
  beforeNext: { blockId: NEXT_ID, after: false },
} as const;
const KINDS = ["paragraph", "table"] as const;
type Insertion = { side: keyof typeof SIDES; kind: (typeof KINDS)[number] };

const operationOf = (
  { side, kind }: Insertion,
  index: number,
): FolioDocumentOperation => {
  const { blockId, after } = SIDES[side];
  const id = `insert-${index}`;
  return kind === "table"
    ? {
        id,
        type: "insertTable",
        blockId,
        position: after ? "after" : "before",
        rows: [[`New ${index}`]],
      }
    : {
        id,
        type: after ? "insertAfterBlock" : "insertBeforeBlock",
        blockId,
        text: `New ${index}`,
      };
};

const wordsOf = (reviewer: FolioDocxReviewer) =>
  reviewer
    .snapshot()
    .blocks.map(({ text }) => text)
    .filter((text) => text !== "")
    .join("|");

const PLACES = (["afterHost", "beforeNext"] as const).flatMap((side) =>
  KINDS.map((kind) => ({ side, kind })),
);
const PAIRS = PLACES.flatMap((first) =>
  PLACES.map((second) => [first, second]),
);
const PARAGRAPHS = PLACES.filter(({ kind }) => kind === "paragraph");
const BEFORE_HOST = { side: "beforeHost", kind: "paragraph" } as const;
const BATCHES = [
  ...PAIRS,
  ...PARAGRAPHS.flatMap((first) =>
    PARAGRAPHS.flatMap((second) =>
      PARAGRAPHS.map((third) => [first, second, third]),
    ),
  ),
];

const MODES = ["direct", "tracked-changes", "suggested"] as const;

const applied = (
  reviewer: FolioDocxReviewer,
  mode: (typeof MODES)[number],
  operations: FolioDocumentOperation[],
) =>
  reviewer.applyDocumentOperations(
    { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );

describe("blocks put after a paragraph that holds text boxes", () => {
  for (const mode of MODES) {
    for (const boxes of [0, 1, 2]) {
      test(`${mode}, ${boxes} boxes: land in the order the batch names them`, async () => {
        const source = await packageWith(boxes);
        const failures: string[] = [];
        for (const insertions of BATCHES) {
          // A suggestion places no table.
          if (
            mode === "suggested" &&
            insertions.some(({ kind }) => kind === "table")
          )
            continue;
          const named = insertions
            .map(({ side, kind }) => `${side} ${kind}`)
            .join(", ");
          // Under batch contract §3.3, insertions after Host land right after
          // Host (in listed order) and insertions before Next land right before
          // Next (in listed order).
          const afterHostLabels = insertions.flatMap(({ side }, index) =>
            side === "afterHost" ? [`New ${index}`] : [],
          );
          const beforeNextLabels = insertions.flatMap(({ side }, index) =>
            side === "beforeNext" ? [`New ${index}`] : [],
          );
          const expected = [
            "Host",
            ...Array.from({ length: boxes }, (_, index) => `Box ${index}`),
            ...afterHostLabels,
            ...beforeNextLabels,
            "Next",
            "Closing",
          ].join("|");
          const reviewer = await FolioDocxReviewer.fromBuffer(source);
          const result = applied(reviewer, mode, insertions.map(operationOf));
          const readings: [string, string][] = [["live", wordsOf(reviewer)]];
          for (const { suggestionId } of result.applied)
            if (suggestionId !== undefined)
              reviewer.acceptSuggestion(suggestionId);
          const saved = await FolioDocxReviewer.fromBuffer(
            await reviewer.toBuffer(),
          );
          readings.push(["saved", wordsOf(saved)]);
          saved.acceptAll();
          readings.push(["accepted", wordsOf(saved)]);
          if (result.skipped.length > 0)
            failures.push(
              `${named}: skipped ${JSON.stringify(result.skipped)}`,
            );
          for (const [view, words] of readings)
            if (words !== expected) failures.push(`${named}: ${view} ${words}`);
        }
        expect(failures).toEqual([]);
      }, 30_000);
    }
  }

  const EDITS: Record<string, FolioDocumentOperation[]> = {
    "the paragraph deleted": [
      { id: "host", type: "deleteBlock", blockId: HOST_ID },
    ],
    "the next one deleted": [
      { id: "next", type: "deleteBlock", blockId: NEXT_ID },
    ],
    "both deleted": [
      { id: "host", type: "deleteBlock", blockId: HOST_ID },
      { id: "next", type: "deleteBlock", blockId: NEXT_ID },
    ],
    "the two joined": [
      { id: "join", type: "mergeBlockWithNext", blockId: HOST_ID },
    ],
    "the two joined, the next one emptied": [
      { id: "join", type: "mergeBlockWithNext", blockId: HOST_ID },
      { id: "next", type: "deleteBlock", blockId: NEXT_ID },
    ],
  };
  /** Whether `operation` needs the paragraph after the host. */
  const namesNext = (operation: FolioDocumentOperation) =>
    operation.type === "mergeBlockWithNext" ||
    ("blockId" in operation && operation.blockId === NEXT_ID);
  const ARRANGEMENTS = [
    { when: "pending before the batch", follows: "paragraph" },
    { when: "pending before the batch", follows: "table" },
    { when: "pending before the batch", follows: "bookmark" },
    { when: "first in the batch", follows: "paragraph" },
    { when: "pending before the batch", follows: "last paragraph" },
    { when: "first in the batch", follows: "last paragraph" },
    { when: "pending before the batch", follows: "document end" },
    { when: "first in the batch", follows: "document end" },
    { when: "last in the batch", follows: "paragraph" },
  ] as const;
  const BESIDE = [
    ...PLACES.map((place) => [place]),
    ...PAIRS.filter(([first, second]) => first?.kind === second?.kind),
    ...PARAGRAPHS.flatMap((place) => [
      [BEFORE_HOST, place],
      [place, BEFORE_HOST],
    ]),
  ];

  /** What a reader lists, and what was refused, at each stage of a review. */
  const reviewed = async ({
    source,
    mode,
    earlier,
    operations,
  }: {
    source: ArrayBuffer;
    mode: (typeof MODES)[number];
    earlier: FolioDocumentOperation[];
    operations: FolioDocumentOperation[];
  }) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(source);
    const before =
      earlier.length === 0
        ? []
        : applied(reviewer, "tracked-changes", earlier).skipped;
    const batch = applied(reviewer, mode, operations);
    const live = wordsOf(reviewer);
    for (const { suggestionId } of batch.applied)
      if (suggestionId !== undefined) reviewer.acceptSuggestion(suggestionId);
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    const saved = wordsOf(reopened);
    reopened.acceptAll();
    const refused = [...before, ...batch.skipped].map(
      ({ id, reason }) => `${id} ${reason}`,
    );
    return { refused, readings: [live, saved, wordsOf(reopened)] };
  };

  /**
   * `words` without the boxes, read where they belong: right after the
   * paragraph they are drawn in, or first, where its words were, while its
   * deletion is pending.
   */
  const withoutBoxes = (words: string) => {
    const texts = words.split("|");
    const at = texts.indexOf("Box 0");
    const placed =
      texts[at + 1] === "Box 1" &&
      (texts[at - 1]?.startsWith("Host") === true ||
        !texts.some((text) => text.startsWith("Host")));
    return (placed ? texts.toSpliced(at, 2) : texts).join("|");
  };

  for (const mode of ["direct", "tracked-changes"] as const) {
    test(`${mode}: a table after the document's last paragraph keeps a paragraph after it`, async () => {
      const operations = [operationOf({ side: "afterHost", kind: "table" }, 0)];
      for (const boxes of [0, 2]) {
        const source = await packageWith(boxes, "document end");
        const reviewer = await FolioDocxReviewer.fromBuffer(source);
        expect(applied(reviewer, mode, operations).skipped).toEqual([]);
        const saved = await FolioDocxReviewer.fromBuffer(
          await reviewer.toBuffer(),
        );
        expect(saved.snapshot().blocks.map(({ text }) => text)).toEqual([
          "Opening",
          "Host",
          ...Array.from({ length: boxes }, (_, index) => `Box ${index}`),
          "New 0",
          "",
        ]);
      }
    });
  }

  for (const mode of MODES) {
    for (const { when, follows } of ARRANGEMENTS) {
      test(`${mode}, an edit ${when}, before a ${follows}: land where they do without the boxes`, async () => {
        const plain = await packageWith(0, follows);
        const boxed = await packageWith(2, follows);
        const failures: string[] = [];
        // Whether a merge into an emptied last paragraph had anything left to
        // do is reported apart; the document comes out the same.
        const reported = (refused: string[]) =>
          follows === "last paragraph"
            ? refused.filter((entry) => entry !== "join noopOperation")
            : refused;
        for (const insertions of BESIDE) {
          // A suggestion places no table.
          if (
            mode === "suggested" &&
            insertions.some(({ kind }) => kind === "table")
          )
            continue;
          const inserted = insertions.map(operationOf);
          for (const [name, edits] of Object.entries(EDITS)) {
            const operations = [...edits, ...inserted];
            if (follows === "document end" && operations.some(namesNext))
              continue;
            const pending = when === "pending before the batch";
            const batch = {
              mode,
              earlier: pending ? edits : [],
              operations: [
                ...(when === "first in the batch" ? edits : []),
                ...inserted,
                ...(when === "last in the batch" ? edits : []),
              ],
            };
            const unboxed = await reviewed({ source: plain, ...batch });
            const expected = {
              ...unboxed,
              refused: reported(unboxed.refused),
            };
            const actual = await reviewed({ source: boxed, ...batch });
            const [live, saved, accepted] = actual.readings;
            const found = {
              refused: reported(actual.refused),
              readings: actual.readings.map(withoutBoxes),
            };
            const boxesStay = expected.readings.at(-1)?.includes("Host");
            if (
              JSON.stringify(found) !== JSON.stringify(expected) ||
              live !== saved ||
              accepted?.includes("Box 0|Box 1") !== boxesStay
            )
              failures.push(
                `${name}, ${insertions.map(({ side, kind }) => `${side} ${kind}`).join(", ")}: ${JSON.stringify(actual)} without boxes ${JSON.stringify(expected)}`,
              );
          }
        }
        expect(failures).toEqual([]);
      }, 120_000);
    }
  }
});
