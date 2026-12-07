/**
 * A paragraph whose pending join runs it into a paragraph the batch deletes
 * goes whole with it, tracked: the deletion takes the joined words. Read so
 * beside the batch's tables, a deleted last paragraph retires no break across
 * a table put before the run, and a deleted paragraph before the run stays,
 * emptied, between that table and the next. Every input order reads the same
 * applied directly and accepted, and rejecting gives the original back.
 */
import { expect, test } from "bun:test";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { toArrayBuffer } from "../utils/docxInput";
import { FolioDocxReviewer } from "./headless";

type Mode = "direct" | "tracked-changes";

const OPENING = "Opening clause.";
const PREVIOUS = "Previous clause.";
const ANCHOR = "Anchor clause.";
const ADDED = "Added clause.";

type Ids = { opening: string; anchor: string; added: string };

type Shape = {
  /** A table and a closing paragraph after the anchor. */
  closingTable: boolean;
  /** The earlier batch adds a paragraph after this one. */
  addAfter: keyof Omit<Ids, "added">;
  /** The later batch's table. */
  table: (ids: Ids) => FolioDocumentOperation;
};

const SHAPES = {
  // The added paragraph ends the body; the table goes after the opening one.
  tableAfterOpening: {
    closingTable: false,
    addAfter: "anchor",
    table: ({ opening }) => ({
      id: "table",
      type: "insertTable",
      blockId: opening,
      rows: [["Put"]],
    }),
  },
  // The added paragraph follows the opening one; the table goes before it.
  tableBeforeAdded: {
    closingTable: true,
    addAfter: "opening",
    table: ({ added }) => ({
      id: "table",
      type: "insertTable",
      blockId: added,
      position: "before",
      rows: [["Put"]],
    }),
  },
} as const satisfies Record<string, Shape>;

const open = async ({ closingTable }: Shape) => {
  const document = fromMarkdown(
    [
      OPENING,
      PREVIOUS,
      ANCHOR,
      ...(closingTable
        ? ["| After one | After two |\n| --- | --- |", "Closing clause."]
        : []),
    ].join("\n\n"),
  );
  const bytes = (await ensureParaIds(await createDocx(document))).docx;
  return FolioDocxReviewer.fromBuffer(await toArrayBuffer(bytes), {
    author: "Reviewer",
  });
};

const blocksOf = (reviewer: FolioDocxReviewer) =>
  reviewer
    .getContent()
    .map(({ text, table }) => ({ text, table: table?.tableIndex ?? null }));

type Kind = "table" | "deleteAnchor" | "deleteAdded";

const replay = async (shape: Shape, order: readonly Kind[], mode: Mode) => {
  const reviewer = await open(shape);
  const original = blocksOf(reviewer);
  const id = (text: string) =>
    reviewer.getContent().find((entry) => entry.text.startsWith(text))?.id ??
    `missing ${text}`;
  const apply = (operations: FolioDocumentOperation[]) =>
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        atomic: false,
        operations,
      },
      { undefinedReferences: "refuse" },
    );
  const opening = id(OPENING);
  const anchor = id(ANCHOR);
  // The join goes in the batches' mode: directly, the anchor holds its words.
  expect(
    apply([
      {
        id: "join",
        type: "mergeBlockWithNext",
        blockId: id(PREVIOUS),
        separator: " ",
      },
    ]).skipped,
  ).toEqual([]);
  expect(
    apply([
      {
        id: "add",
        type: "insertAfterBlock",
        blockId: { opening, anchor }[shape.addAfter],
        text: ADDED,
      },
    ]).skipped,
  ).toEqual([]);
  const ids = { opening, anchor, added: id(ADDED) };
  const operations = {
    table: shape.table(ids),
    deleteAnchor: { id: "delete-anchor", type: "deleteBlock", blockId: anchor },
    deleteAdded: {
      id: "delete-added",
      type: "deleteBlock",
      blockId: ids.added,
    },
  } as const satisfies Record<Kind, FolioDocumentOperation>;
  expect(apply(order.map((kind) => operations[kind])).skipped).toEqual([]);
  const rejected = reviewer.fork();
  rejected.rejectAll();
  reviewer.acceptAll();
  return {
    original,
    accepted: blocksOf(reviewer),
    rejected: blocksOf(rejected),
  };
};

const ORDERS: (readonly Kind[])[] = [
  ["table", "deleteAnchor", "deleteAdded"],
  ["table", "deleteAdded", "deleteAnchor"],
  ["deleteAnchor", "table", "deleteAdded"],
  ["deleteAnchor", "deleteAdded", "table"],
  ["deleteAdded", "table", "deleteAnchor"],
  ["deleteAdded", "deleteAnchor", "table"],
];

const cases = Object.entries(SHAPES).flatMap(([name, shape]) =>
  ORDERS.map(
    (order) => [`${name}: ${order.join(", ")}`, shape, order] as const,
  ),
);

test.each(cases)(
  "a paragraph joined into a deleted one goes with it beside a table: %s",
  async (_, shape, order) => {
    const direct = await replay(shape, order, "direct");
    const tracked = await replay(shape, order, "tracked-changes");
    expect(tracked.accepted).toEqual(direct.accepted);
    expect(tracked.rejected).toEqual(tracked.original);
  },
);
