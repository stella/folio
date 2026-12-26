/**
 * Tables a batch puts after a paragraph replay beside the paragraph after it
 * unless the batch removes that one first. Tracked, a deletion removes
 * outright a paragraph its author's own insertion added whole, which a
 * paragraph the batch puts after the story's last one makes of it as the
 * batch runs: the tables then replay after the paragraph they were put
 * after. Every input order reads the same applied directly and accepted, and
 * rejecting gives the original back.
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

const ANCHOR = "Anchor clause.";
const ADDED = "Added clause.";

type Kind = "first" | "second" | "after" | "deleteAdded" | "deleteAnchor";

const blocksOf = (reviewer: FolioDocxReviewer) =>
  reviewer
    .getContent()
    .map(({ text, table }) => ({ text, table: table?.tableIndex ?? null }));

const replay = async (order: readonly Kind[], mode: Mode) => {
  const document = fromMarkdown(
    ["Opening clause.", "Previous clause.", ANCHOR].join("\n\n"),
  );
  const bytes = (await ensureParaIds(await createDocx(document))).docx;
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await toArrayBuffer(bytes),
    { author: "Reviewer" },
  );
  const original = blocksOf(reviewer);
  const id = (text: string) =>
    reviewer.getContent().find((entry) => entry.text === text)?.id ??
    `missing ${text}`;
  const apply = (operations: FolioDocumentOperation[]) =>
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        atomic: false,
        operations,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
  const anchor = id(ANCHOR);
  expect(
    apply([
      { id: "add", type: "insertAfterBlock", blockId: anchor, text: ADDED },
    ]).skipped,
  ).toEqual([]);
  const added = id(ADDED);
  const operations = {
    first: {
      id: "first",
      type: "insertTable",
      blockId: anchor,
      rows: [["First"]],
    },
    second: {
      id: "second",
      type: "insertTable",
      blockId: anchor,
      rows: [["Second"]],
    },
    after: {
      id: "after",
      type: "insertAfterBlock",
      blockId: added,
      text: "Put clause.",
    },
    deleteAdded: { id: "delete-added", type: "deleteBlock", blockId: added },
    deleteAnchor: { id: "delete-anchor", type: "deleteBlock", blockId: anchor },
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
  ["first", "second", "after", "deleteAdded"],
  ["deleteAnchor", "first", "second", "after", "deleteAdded"],
  ["after", "first", "second", "deleteAdded"],
  ["deleteAdded", "after", "second", "first"],
  ["second", "deleteAdded", "after", "first"],
  ["first", "after", "deleteAdded"],
  // `deleteAdded, first, deleteAnchor, after` runs `deleteAnchor` before
  // `after`, so tracked `insertAfterBlock` is refused on the pending mark
  // deletion (matching single calls in listed order).
];

test.each(ORDERS.map((order) => [order.join(", "), order] as const))(
  "tables put after a paragraph replay after it beside one taken back whole: %s",
  async (_, order) => {
    const direct = await replay(order, "direct");
    const tracked = await replay(order, "tracked-changes");
    expect(tracked.accepted).toEqual(direct.accepted);
    expect(tracked.rejected).toEqual(tracked.original);
  },
);
