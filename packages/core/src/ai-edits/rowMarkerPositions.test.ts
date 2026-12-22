/**
 * A marker between a row's cells is stored by the number of cells before it,
 * counting the cells a vertical merge continues into the row. Every layout
 * here keeps each marker between the same two cells through an edit beside
 * the row, a save and a reopen.
 */

import { describe, expect, test } from "bun:test";

import { gridSpanInColumns } from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import { parseShapeDocument } from "../__tests__/editorHarness";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

/** A row's grid: an own cell, a merge continued into it, or an omitted slot. */
type Slot = { kind: "own" | "merged" | "omitted"; span: number };
const own = { kind: "own", span: 1 } as const satisfies Slot;
const merged = { kind: "merged", span: 1 } as const satisfies Slot;
const wide = { kind: "own", span: 2 } as const satisfies Slot;
const wideMerged = { kind: "merged", span: 2 } as const satisfies Slot;
const omitted = { kind: "omitted", span: 1 } as const satisfies Slot;

const LAYOUTS = {
  "a merge in the first column": [merged, own, own],
  "a merge between own cells": [own, merged, own],
  "a merge in the last column": [own, own, merged],
  "two merges apart": [merged, own, merged, own],
  "two merges side by side": [own, merged, merged],
  "a wide cell before a merge": [wide, merged, own],
  "a wide merge": [own, wideMerged, own],
  "an omitted last column after a merge": [own, merged, omitted],
  "an omitted first column before a merge": [omitted, merged, own],
} as const satisfies Record<string, readonly Slot[]>;

const MARKER_ROW = 2;
const ROW_COUNT = 4;
const idOf = (row: number, column: number) => `10000${row}0${column}`;

const COMMENT_START = '<w:commentRangeStart w:id="3"/>';
const COMMENT_END = '<w:commentRangeEnd w:id="3"/>';

type Marker = {
  /** What stands between the row's cells. */
  xml: string;
  /** What the paragraphs before and after the table hold of the same range. */
  before?: string;
  after?: string;
};
const MARKERS = {
  bookmark: {
    xml: '<w:bookmarkStart w:id="7" w:name="point"/><w:bookmarkEnd w:id="7"/>',
  },
  "comment range's start": { xml: COMMENT_START, after: COMMENT_END },
  "comment range's end": { xml: COMMENT_END, before: COMMENT_START },
  "move range": {
    xml: '<w:moveFromRangeStart w:id="8" w:name="move" w:author="A" w:date="2026-01-02T03:04:05Z"/><w:moveFromRangeEnd w:id="8"/>',
  },
  "bookmark in custom XML": {
    xml: '<w:customXml w:uri="urn:x" w:element="e"><w:bookmarkStart w:id="7" w:name="point"/><w:bookmarkEnd w:id="7"/></w:customXml>',
  },
} as const satisfies Record<string, Marker>;

const cellXml = (slot: Slot, row: number, column: number): string => {
  const merge =
    slot.kind === "merged"
      ? `<w:vMerge w:val="${row === 0 ? "restart" : "continue"}"/>`
      : "";
  const span = slot.span > 1 ? `<w:gridSpan w:val="${slot.span}"/>` : "";
  const text =
    slot.kind === "merged" && row > 0
      ? ""
      : `<w:r><w:t>r${row}c${column}</w:t></w:r>`;
  return `<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>${span}${merge}</w:tcPr><w:p w14:paraId="${idOf(row, column)}">${text}</w:p></w:tc>`;
};

const rowXml = (
  layout: readonly Slot[],
  row: number,
  marker?: { at: number; xml: string },
): string => {
  const filled = row !== MARKER_ROW;
  const cells = layout.flatMap((slot, column) =>
    slot.kind === "omitted" && !filled
      ? []
      : [cellXml(slot.kind === "omitted" ? own : slot, row, column)],
  );
  const omission = (slot: Slot | undefined, name: string) =>
    !filled && slot?.kind === "omitted" ? `<w:${name} w:val="1"/>` : "";
  const properties = `${omission(layout.at(0), "gridBefore")}${omission(layout.at(-1), "gridAfter")}`;
  if (marker) cells.splice(marker.at, 0, marker.xml);
  return `<w:tr>${properties === "" ? "" : `<w:trPr>${properties}</w:trPr>`}${cells.join("")}</w:tr>`;
};

const docxWith = async (
  layout: readonly Slot[],
  marker: Marker & { at: number },
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createDocx(createEmptyDocument()));
  const columns = layout.reduce((sum, { span }) => sum + span, 0);
  const rows = Array.from({ length: ROW_COUNT }, (_, row) =>
    rowXml(layout, row, row === MARKER_ROW ? marker : undefined),
  );
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body><w:p w14:paraId="20000003"><w:r><w:t>Lead</w:t></w:r>${marker.before ?? ""}</w:p><w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(columns)}</w:tblGrid>${rows.join("")}</w:tbl><w:p w14:paraId="20000001"><w:r><w:t>Tail</w:t></w:r>${marker.after ?? ""}${marker.before || marker.after ? '<w:r><w:commentReference w:id="3"/></w:r>' : ""}</w:p></w:body></w:document>`,
  );
  zip.set(
    "word/comments.xml",
    `<?xml version="1.0" encoding="UTF-8"?><w:comments ${NS}><w:comment w:id="3" w:author="A"><w:p w14:paraId="20000002"><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>`,
  );
  const patched = async (name: string, before: string, added: string) => {
    const xml = (await zip.entry(name)?.text()) ?? "";
    if (!xml.includes("comments.xml"))
      zip.set(name, xml.replace(before, `${added}${before}`));
  };
  await patched(
    "word/_rels/document.xml.rels",
    "</Relationships>",
    '<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
  );
  await patched(
    "[Content_Types].xml",
    "</Types>",
    '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
  );
  return (await zip.generate()).slice().buffer;
};

/** The marker row's children: each cell by its paragraph, each marker by name. */
const childrenOf = (xml: string): string[] => {
  const row = [...xml.matchAll(/<w:tr[ >].*?<\/w:tr>/gsu)]
    .map(([match]) => match)
    .find((match) => match.includes(`"${idOf(MARKER_ROW, 0).slice(0, -1)}`));
  const children =
    row?.matchAll(
      /<w:tc[ >].*?<\/w:tc>|<\/?w:(?:bookmark|commentRange|moveFromRange)(?:Start|End)|<\/?w:customXml(?=[ >])/gsu,
    ) ?? [];
  return [...children].map(([child]) =>
    child.startsWith("<w:tc")
      ? (/w14:paraId="([^"]*)"/u.exec(child)?.[1] ?? "cell")
      : child,
  );
};

const savedXml = async (buffer: ArrayBuffer): Promise<string> =>
  (await (await ZipArchive.read(buffer)).entry("word/document.xml")?.text()) ??
  "";

/** The marker row of the model: its cells, and every marker it positions. */
const markerRowOf = (document: Document) => {
  const table = document.package.document.content.find(
    ({ type }) => type === "table",
  );
  const row = table?.type === "table" ? table.rows[MARKER_ROW] : undefined;
  if (row === undefined) throw new TypeError("Expected the marker row");
  return {
    cells: row.cells.map(({ formatting }) => ({
      merge: formatting?.vMerge,
      span: gridSpanInColumns(formatting?.gridSpan),
    })),
    bookmarks: row.bookmarks,
    moves: row.moveRangeMarkers,
    captured: row.preserved,
  };
};

/** The first own cell of a row, which is where an edit can address the row. */
const anchorIn = (layout: readonly Slot[], row: number) =>
  idOf(
    row,
    layout.findIndex(({ kind }) => kind === "own"),
  );

const EDITS = {
  "a text edit": (layout) => ({
    id: "edit",
    type: "replaceBlock",
    blockId: anchorIn(layout, 1),
    text: "Other",
  }),
  "a row inserted above": (layout) => ({
    id: "edit",
    type: "insertTableRow",
    blockId: anchorIn(layout, MARKER_ROW),
    position: "before",
  }),
  "a row inserted below": (layout) => ({
    id: "edit",
    type: "insertTableRow",
    blockId: anchorIn(layout, MARKER_ROW),
    position: "after",
  }),
  "the row above deleted": (layout) => ({
    id: "edit",
    type: "deleteTableRow",
    blockId: anchorIn(layout, MARKER_ROW - 1),
  }),
  "the row below deleted": (layout) => ({
    id: "edit",
    type: "deleteTableRow",
    blockId: anchorIn(layout, MARKER_ROW + 1),
  }),
} as const satisfies Record<
  string,
  (layout: readonly Slot[]) => FolioDocumentOperation
>;

describe.each(Object.entries(LAYOUTS))(
  "%s",
  (_name, layout: readonly Slot[]) => {
    const cellCount = layout.filter(({ kind }) => kind !== "omitted").length;
    for (const [markerName, marker] of Object.entries<Marker>(MARKERS)) {
      test(`keeps a ${markerName} in place through the editor document`, async () => {
        for (let at = 0; at <= cellCount; at++) {
          const source = await parseShapeDocument(
            new Uint8Array(await docxWith(layout, { ...marker, at })),
          );
          const converted = fromProseDoc(toProseDoc(source), source, {
            stylesheetSource: { type: "package" },
          });
          expect({ at, row: markerRowOf(converted) }).toEqual({
            at,
            row: markerRowOf(source),
          });
        }
      });

      for (const [editName, edit] of Object.entries(EDITS)) {
        test(`keeps a ${markerName} in place through ${editName}`, async () => {
          for (const mode of ["direct", "tracked-changes"] as const) {
            for (let at = 0; at <= cellCount; at++) {
              const source = await docxWith(layout, { ...marker, at });
              const expected = childrenOf(await savedXml(source));
              const reviewer = await FolioDocxReviewer.fromBuffer(source);
              const result = reviewer.applyDocumentOperations(
                {
                  version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                  mode,
                  operations: [edit(layout)],
                },
                {
                  snapshot: reviewer.snapshot(),
                  undefinedReferences: "refuse",
                },
              );
              expect({ at, mode, skipped: result.skipped }).toEqual({
                at,
                mode,
                skipped: [],
              });
              const saved = await reviewer.toBuffer();
              expect({
                at,
                mode,
                row: childrenOf(await savedXml(saved)),
              }).toEqual({ at, mode, row: expected });
              const reopened = await FolioDocxReviewer.fromBuffer(saved);
              expect(
                childrenOf(await savedXml(await reopened.toBuffer())),
              ).toEqual(expected);
            }
          }
        });
      }
    }
  },
);
