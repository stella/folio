/**
 * Tables a batch puts before a cell's last paragraph land after the cell's
 * table, before the paragraph that follows it. When the batch also deletes
 * that paragraph and an earlier tracked insertion of the same author added
 * it whole, the tracked deletion takes it back outright, as the direct one
 * removes it: the tables then replay beside the table, not before it.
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

const ADDED = "Added clause.";

const open = async () => {
  const document = fromMarkdown(
    ["Opening clause.", "Previous clause.", "Anchor clause."].join("\n\n"),
  );
  document.package.document.content = [
    {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            { type: "tableCell", content: document.package.document.content },
          ],
        },
      ],
    },
    {
      type: "paragraph",
      content: [
        { type: "run", content: [{ type: "text", text: "Body clause." }] },
      ],
    },
  ];
  const bytes = (await ensureParaIds(await createDocx(document))).docx;
  return FolioDocxReviewer.fromBuffer(await toArrayBuffer(bytes), {
    author: "Reviewer",
  });
};

const replay = async (mode: Mode) => {
  const reviewer = await open();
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
  expect(
    apply([
      {
        id: "add",
        type: "insertBeforeBlock",
        blockId: id("Body clause."),
        text: ADDED,
      },
    ]).skipped,
  ).toEqual([]);
  const anchor = id("Anchor clause.");
  const result = apply([
    {
      id: "first-table",
      type: "insertTable",
      blockId: anchor,
      position: "before",
      rows: [["First"]],
    },
    {
      id: "second-table",
      type: "insertTable",
      blockId: anchor,
      position: "before",
      rows: [["Second"]],
    },
    { id: "delete-anchor", type: "deleteBlock", blockId: anchor },
    { id: "delete-added", type: "deleteBlock", blockId: id(ADDED) },
  ]);
  expect(result.skipped).toEqual([]);
  reviewer.acceptAll();
  return reviewer
    .getContent()
    .map(({ text, table }) => ({ text, table: table ?? null }));
};

test("a tracked batch takes back a paragraph it added whole where its tables land", async () => {
  const direct = await replay("direct");
  expect(direct.map(({ text }) => text)).not.toContain(ADDED);
  expect(await replay("tracked-changes")).toEqual(direct);
});
