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

const packageWith = async (boxes: number): Promise<ArrayBuffer> => {
  const drawn = Array.from({ length: boxes }, (_, index) => box(index)).join(
    "",
  );
  const zip = new ZipArchive();
  zip.set("[Content_Types].xml", CONTENT_TYPES);
  zip.set("_rels/.rels", ROOT_RELS);
  zip.set("word/_rels/document.xml.rels", DOCUMENT_RELS);
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document ${NAMESPACES}><w:body>${paragraph(HOST_ID, "Host", drawn)}${paragraph(NEXT_ID, "Next")}${paragraph("20000010", "Closing")}<w:sectPr/></w:body></w:document>`,
  );
  return new Uint8Array(await zip.generate({ compression: "store" })).buffer;
};

const SIDES = {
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
const BATCHES = [
  ...PAIRS,
  ...PAIRS.flatMap((pair) => PLACES.map((third) => pair.concat(third))),
];

describe("blocks put after a paragraph that holds text boxes", () => {
  for (const mode of ["direct", "tracked-changes", "suggested"] as const) {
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
          const expected = [
            "Host",
            ...Array.from({ length: boxes }, (_, index) => `Box ${index}`),
            ...insertions.map((_, index) => `New ${index}`),
            "Next",
            "Closing",
          ].join("|");
          const reviewer = await FolioDocxReviewer.fromBuffer(source);
          const result = reviewer.applyDocumentOperations(
            {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              mode,
              operations: insertions.map(operationOf),
            },
            { undefinedReferences: "refuse" },
          );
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

  const PENDING: Record<string, FolioDocumentOperation[]> = {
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
  };
  for (const mode of ["direct", "tracked-changes", "suggested"] as const) {
    for (const [pending, earlier] of Object.entries(PENDING)) {
      test(`${mode}, ${pending}: land where they do without the boxes`, async () => {
        const sources = [await packageWith(0), await packageWith(2)] as const;
        const read = async (source: ArrayBuffer, insertions: Insertion[]) => {
          const reviewer = await FolioDocxReviewer.fromBuffer(source);
          const apply = (
            batchMode: typeof mode,
            operations: FolioDocumentOperation[],
          ) =>
            reviewer.applyDocumentOperations(
              {
                version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                mode: batchMode,
                operations,
              },
              { undefinedReferences: "refuse" },
            );
          const before = apply("tracked-changes", earlier).skipped;
          const { applied, skipped } = apply(mode, insertions.map(operationOf));
          const live = wordsOf(reviewer);
          for (const { suggestionId } of applied)
            if (suggestionId !== undefined)
              reviewer.acceptSuggestion(suggestionId);
          const saved = await FolioDocxReviewer.fromBuffer(
            await reviewer.toBuffer(),
          );
          const reopened = wordsOf(saved);
          saved.acceptAll();
          const bare = (words: string) =>
            words
              .split("|")
              .filter((text) => !text.startsWith("Box "))
              .join("|");
          return JSON.stringify({
            before,
            skipped,
            live: bare(live),
            saved: bare(reopened),
            accepted: bare(wordsOf(saved)),
          });
        };
        const failures: string[] = [];
        for (const insertions of BATCHES) {
          if (
            mode === "suggested" &&
            insertions.some(({ kind }) => kind === "table")
          )
            continue;
          const plain = await read(sources[0], insertions);
          const boxed = await read(sources[1], insertions);
          if (boxed !== plain)
            failures.push(
              `${insertions.map(({ side, kind }) => `${side} ${kind}`).join(", ")}: ${boxed} without boxes ${plain}`,
            );
        }
        expect(failures).toEqual([]);
      }, 60_000);
    }
  }
});
