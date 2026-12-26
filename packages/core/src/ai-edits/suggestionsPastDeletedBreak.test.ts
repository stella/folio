/**
 * Blocks suggested where a pending deletion runs words on into a paragraph
 * that keeps none stand right after those words and hold the deletion while
 * they are pending. They are no change in the file: a save writes the
 * deletion where it was, and rejecting them, in any order, gives back the
 * document, the pending changes in it included.
 */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { Paragraph, ParagraphFormatting } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const DATE = "2026-01-01T00:00:00Z";
const BLOCKS = ["First.", "Second.", "Third."] as const;

type Shape = {
  words?: ParagraphFormatting;
  last?: ParagraphFormatting;
  /** A property change the last paragraph already holds. */
  changedFrom?: ParagraphFormatting;
  /** Whether a paragraph stands after the one the words run into. */
  followed?: true;
};

const SHAPES: Record<string, Shape> = {
  "alike paragraphs": {},
  "paragraphs with other properties": {
    words: { alignment: "end" },
    last: { alignment: "center" },
  },
  "a paragraph amid others": { last: { alignment: "center" }, followed: true },
  "a last paragraph with a pending property change": {
    words: { alignment: "end" },
    last: { alignment: "end" },
    changedFrom: { alignment: "center" },
  },
};

const source = ({ words, last, changedFrom, followed }: Shape) => {
  const document = createEmptyDocument();
  const joined: Paragraph = {
    type: "paragraph",
    paraId: "00000002",
    content: [],
    ...(last === undefined ? {} : { formatting: last }),
  };
  if (changedFrom !== undefined)
    joined.propertyChanges = [
      {
        type: "paragraphPropertyChange",
        info: { id: 90, author: "Editor", date: DATE },
        previousFormatting: changedFrom,
      },
    ];
  document.package.document.content = [
    {
      type: "paragraph",
      paraId: "00000001",
      content: [{ type: "run", content: [{ type: "text", text: "Words." }] }],
      pPrMark: { kind: "del", info: { id: 91, author: "Editor", date: DATE } },
      ...(words === undefined ? {} : { formatting: words }),
    },
    joined,
    ...(followed === undefined
      ? []
      : [{ type: "paragraph" as const, paraId: "00000003", content: [] }]),
  ];
  return createDocx(document);
};

const open = (bytes: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(bytes.slice(0), { author: "Reviewer" });

const suggest = (reviewer: FolioDocxReviewer, blocks: readonly string[]) => {
  const blockId =
    reviewer.snapshot().blocks.at(1)?.id ??
    panic("The fixture lost its second paragraph");
  const operations = blocks.map((text, index): FolioDocumentOperation => ({
    id: text,
    type: "insertBeforeBlock",
    blockId,
    text,
    ...(index === 1
      ? { inheritFormatting: false, alignment: "center" as const }
      : {}),
  }));
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "suggested",
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
};

/** The body as saved, without the ids an insertion mints. */
const savedBody = async (reviewer: FolioDocxReviewer): Promise<string> => {
  const zip = await ZipArchive.read(await reviewer.toBuffer());
  const xml =
    (await zip.entry("word/document.xml")?.text()) ??
    panic("The save has no document part");
  return xml.replace(
    / (?:w:id|w:date|w14:paraId|w14:textId|folio:\w+)="[^"]*"/gu,
    "",
  );
};

const orders = (items: readonly string[]): string[][] =>
  items.length === 0
    ? [[]]
    : items.flatMap((item) =>
        orders(items.filter((other) => other !== item)).map((rest) =>
          [item].concat(rest),
        ),
      );

describe.each(Object.entries(SHAPES))(
  "suggested blocks and %s",
  (_name, shape) => {
    test("a save writes the pending deletion where it was", async () => {
      const bytes = await source(shape);
      const reviewer = await open(bytes);
      const before = reviewer.toDocument();
      suggest(reviewer, BLOCKS);
      expect(reviewer.toDocument()).toEqual(before);
      expect(await savedBody(reviewer)).toBe(
        await savedBody(await open(bytes)),
      );
    });

    test.each(orders(BLOCKS))(
      "rejecting %s, %s, then %s gives the document back",
      async (...order) => {
        const bytes = await source(shape);
        const reviewer = await open(bytes);
        const before = {
          document: reviewer.toDocument(),
          changes: reviewer.getChanges(),
        };
        suggest(reviewer, BLOCKS);
        for (const id of order)
          expect(reviewer.rejectSuggestion(id)).toBe(true);
        expect({
          document: reviewer.toDocument(),
          changes: reviewer.getChanges(),
        }).toEqual(before);
      },
    );

    test.each(orders(BLOCKS.slice(1)))(
      "rejecting %s, then %s leaves what suggesting the first alone does",
      async (...rejected) => {
        const [kept] = BLOCKS;
        const bytes = await source(shape);
        const reviewer = await open(bytes);
        suggest(reviewer, BLOCKS);
        for (const id of rejected)
          expect(reviewer.rejectSuggestion(id)).toBe(true);
        const alone = await open(bytes);
        suggest(alone, [kept]);
        for (const one of [reviewer, alone])
          expect(one.acceptSuggestion(kept)).toBe(true);
        expect(await savedBody(reviewer)).toBe(await savedBody(alone));
        for (const one of [reviewer, alone])
          expect(one.acceptAll().skipped).toEqual([]);
        expect(await savedBody(reviewer)).toBe(await savedBody(alone));
      },
    );
  },
);
