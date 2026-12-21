/**
 * Deleting a paragraph whose mark ends a section before a table, where that
 * mark is another author's pending insertion, on the canonical session: the
 * paragraph keeps its mark and with it its section break, as the direct
 * deletion's join leaves it, so accepting every change gives the direct
 * deletion's document. One after a paragraph that ends a section too
 * goes with its break in every mode.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { BlockContent, Paragraph } from "../types/document";

const INFO = { author: "Earlier", date: "2026-01-02T03:04:05Z" };

const paragraph = (
  paraId: string,
  text: string,
  fields: Partial<Paragraph> = {},
): Paragraph => ({
  type: "paragraph",
  paraId,
  content:
    text === "" ? [] : [{ type: "run", content: [{ type: "text", text }] }],
  ...fields,
});

const OPENING = {
  "has no pending mark": {},
  "has a mark pending deletion": {
    pPrMark: { kind: "del", info: { id: 1, ...INFO } },
  },
} as const satisfies Record<string, Partial<Paragraph>>;

const TABLE: BlockContent = {
  type: "table",
  columnWidths: [2400],
  rows: [
    {
      type: "tableRow",
      cells: [
        {
          type: "tableCell",
          content: [paragraph("00000003", "Cell")],
        },
      ],
    },
  ],
};

const content = (opening: Partial<Paragraph>): BlockContent[] => [
  paragraph("00000001", "Opening", opening),
  paragraph("00000002", "Closing", {
    pPrMark: { kind: "ins", info: { id: 2, ...INFO } },
    sectionProperties: { pageWidth: 11906 },
  }),
  TABLE,
  paragraph("00000004", "Final"),
];

type Read = {
  id: string | undefined;
  text?: string | undefined;
  endsSection?: boolean;
};

/** Each paragraph's id and words, and whether it ends a section. */
const read = (reviewer: FolioDocxReviewer): Read[] =>
  reviewer.toDocument().package.document.content.map((block): Read =>
    block.type === "paragraph"
      ? {
          id: block.paraId,
          text: reviewer.getContent().find(({ id }) => id === block.paraId)
            ?.text,
          endsSection: block.sectionProperties !== undefined,
        }
      : { id: block.type },
  );

const deleted = async (
  opening: Partial<Paragraph>,
  mode: "direct" | "tracked-changes" | "suggested",
) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await createDocx({
      package: { document: { content: content(opening) } },
    }),
    { author: "Editor", session: "canonical" },
  );
  const { skipped } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [{ id: "op", type: "deleteBlock", blockId: "00000002" }],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(skipped).toEqual([]);
  return reviewer;
};

test.each(
  Object.entries(OPENING).map(([state, opening]) => ({ state, opening })),
)(
  "deleting a section-ending paragraph with an added mark before a table, when the paragraph before $state, keeps that mark",
  async ({ opening }) => {
    const direct = await deleted(opening, "direct");
    direct.acceptAll();
    const expected = read(direct);
    expect(expected).toEqual([
      { id: "00000002", text: "Opening", endsSection: true },
      { id: "table" },
      { id: "00000004", text: "Final", endsSection: false },
    ]);
    for (const mode of ["tracked-changes", "suggested"] as const) {
      const reviewer = await deleted(opening, mode);
      // The added mark is not deleted: it keeps the section break.
      expect(
        reviewer
          .getChanges()
          .filter(
            ({ type, blockId }) =>
              type === "paragraphMarkDeleted" && blockId === "00000002",
          ),
      ).toEqual([]);
      for (const { suggestionId } of reviewer.exportPendingSuggestions())
        reviewer.acceptSuggestion(suggestionId);
      reviewer.acceptAll();
      expect(read(reviewer)).toEqual(expected);
    }
  },
);

const BETWEEN = {
  "nothing stands": [],
  "a bookmark starts": [{ type: "bookmarkStart", id: 90, name: "Kept" }],
} as const satisfies Record<string, BlockContent[]>;

test.each(
  Object.entries(BETWEEN).map(([between, standing]) => ({
    between,
    standing,
  })),
)(
  "deleting a section-ending paragraph before a table after one that ends a section too, where $between between them, takes its break in every mode",
  async ({ standing }) => {
    const bytes = await createDocx({
      package: {
        document: {
          content: [
            paragraph("00000001", "Opening", {
              sectionProperties: { pageWidth: 11906 },
            }),
            ...standing,
            paragraph("00000002", "Closing", {
              sectionProperties: { pageWidth: 12240 },
            }),
            TABLE,
          ],
        },
      },
    });
    const results = [];
    for (const mode of ["direct", "tracked-changes", "suggested"] as const) {
      const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Editor",
        session: "canonical",
      });
      const { skipped } = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [{ id: "op", type: "deleteBlock", blockId: "00000002" }],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      expect(skipped).toEqual([]);
      for (const { suggestionId } of reviewer.exportPendingSuggestions())
        reviewer.acceptSuggestion(suggestionId);
      reviewer.acceptAll();
      results.push(read(reviewer));
    }
    expect(results[0]?.slice(0, 1)).toEqual([
      { id: "00000001", text: "Opening", endsSection: true },
    ]);
    expect(results[1]).toEqual(results[0]);
    expect(results[2]).toEqual(results[0]);
  },
);

const GOES_WHOLE = {
  "first in its container": [],
  "after a paragraph that ends a section": [
    paragraph("00000001", "Opening", {
      sectionProperties: { pageWidth: 11906 },
    }),
  ],
} as const satisfies Record<string, BlockContent[]>;

test.each(
  Object.entries(GOES_WHOLE).map(([place, before]) => ({ place, before })),
)(
  "deleting a section-ending paragraph with an added mark before a table $place takes it whole in every mode",
  async ({ before }) => {
    const bytes = await createDocx({
      package: {
        document: {
          content: [
            ...before,
            paragraph("00000002", "Closing", {
              pPrMark: { kind: "ins", info: { id: 2, ...INFO } },
              sectionProperties: { pageWidth: 12240 },
            }),
            TABLE,
            paragraph("00000004", "Final"),
          ],
        },
      },
    });
    const results = [];
    for (const mode of ["direct", "tracked-changes", "suggested"] as const) {
      const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Editor",
        session: "canonical",
      });
      const { skipped } = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [{ id: "op", type: "deleteBlock", blockId: "00000002" }],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      expect(skipped).toEqual([]);
      for (const { suggestionId } of reviewer.exportPendingSuggestions())
        reviewer.acceptSuggestion(suggestionId);
      reviewer.acceptAll();
      results.push(read(reviewer));
    }
    expect(results[0]?.some(({ id }) => id === "00000002")).toBe(false);
    expect(results[1]).toEqual(results[0]);
    expect(results[2]).toEqual(results[0]);
  },
);
