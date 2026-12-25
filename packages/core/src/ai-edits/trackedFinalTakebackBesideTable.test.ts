/**
 * A story's last paragraph, added whole by an earlier tracked insertion of
 * the same author, deleted by a batch that puts a table between it and the
 * paragraph before it: directly the table lands and the paragraph stays,
 * emptied, after it. Tracked, the deletion takes back the added words only,
 * not the break before them, whichever of the two runs first, so the table
 * has the same gap to land in. Every case, in every input order, reads the
 * same applied directly and accepted, and rejecting gives the original back.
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

type Case = {
  /** The block before the deleted paragraph. */
  before: "paragraph" | "table";
  /** The table goes before the added paragraph or after the one before it. */
  table: "beforeAdded" | "afterAnchor";
  /** The later batch's operations, by kind, in input order. */
  order: readonly ("table" | "deleteAnchor" | "deleteAdded")[];
};

const ANCHOR = "Anchor clause.";
const ADDED = "Added clause.";

const open = async (before: Case["before"]) => {
  const document = fromMarkdown(
    [
      "Opening clause.",
      before === "table"
        ? "| Before one | Before two |\n| --- | --- |\n| Before three | Before four |"
        : "Previous clause.",
      ANCHOR,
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

const replay = async ({ before, table, order }: Case, mode: Mode) => {
  const reviewer = await open(before);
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
    table: {
      id: "table",
      type: "insertTable",
      ...(table === "beforeAdded"
        ? { blockId: added, position: "before" }
        : { blockId: anchor, position: "after" }),
      rows: [["Put"]],
    },
    deleteAnchor: { id: "delete-anchor", type: "deleteBlock", blockId: anchor },
    deleteAdded: { id: "delete-added", type: "deleteBlock", blockId: added },
  } as const satisfies Record<Case["order"][number], FolioDocumentOperation>;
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

/** Every input order of the later batch, with and without the anchor's deletion. */
const ORDERS: Case["order"][] = [
  ["table", "deleteAdded"],
  ["deleteAdded", "table"],
  ["table", "deleteAnchor", "deleteAdded"],
  ["table", "deleteAdded", "deleteAnchor"],
  ["deleteAnchor", "table", "deleteAdded"],
  ["deleteAnchor", "deleteAdded", "table"],
  ["deleteAdded", "table", "deleteAnchor"],
  ["deleteAdded", "deleteAnchor", "table"],
];

const cases: Case[] = (["paragraph", "table"] as const).flatMap((before) =>
  (["beforeAdded", "afterAnchor"] as const).flatMap((table) =>
    ORDERS.filter(
      // Under listed-order execution (batch rule "The rule"), deleting both
      // `anchor` and `added` before `table` (when a paragraph precedes
      // `anchor`) leaves `anchor`'s break pending deletion when `table` runs,
      // matching single calls in listed order.
      (order) =>
        !(
          before === "paragraph" &&
          order.indexOf("deleteAnchor") !== -1 &&
          order.indexOf("deleteAnchor") < order.indexOf("table") &&
          order.indexOf("deleteAdded") < order.indexOf("table")
        ),
    ).map((order) => ({ before, table, order })),
  ),
);

test.each(cases.map((drawn) => [JSON.stringify(drawn), drawn] as const))(
  "a tracked deletion of a last paragraph added whole keeps the gap a table is put in: %s",
  async (_, drawn) => {
    const direct = await replay(drawn, "direct");
    const tracked = await replay(drawn, "tracked-changes");
    expect(tracked.accepted).toEqual(direct.accepted);
    expect(tracked.rejected).toEqual(tracked.original);
  },
);
