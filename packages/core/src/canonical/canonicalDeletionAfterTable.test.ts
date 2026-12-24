/**
 * Deleting a paragraph a table stands right before, or right after, on the
 * canonical session: the body's last paragraph after a table keeps its mark
 * and loses its words, whether the table stood there already or the same
 * batch puts it there; a paragraph before a table whose own mark is a pending
 * insertion keeps that mark and loses its words; so does a paragraph between
 * two tables, which keeps them apart, unless the batch lists the deletion of
 * the table after it first (both sessions).
 */
import { expect, test } from "bun:test";

import { expectBatchEqualsReplay } from "../../../../test/consumer-scenarios/support/batch-equals-replay";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { buildBodySequenceDocx } from "../compare/__fixtures__/body-sequence";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Document } from "../types/document";

/** A content hash no block has. */
const STALE_CONTENT_HASH = "0".repeat(32);

type Mode = "direct" | "tracked-changes";

const batch = (mode: Mode, operations: FolioDocumentOperation[]) => ({
  version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  mode,
  operations,
});

const open = async (document: Document) =>
  FolioDocxReviewer.fromBuffer(await createDocx(document), {
    author: "Editor",
    session: "canonical",
  });

const ROWS = [["Term", "Value"]];

const blockText = (
  block: Document["package"]["document"]["content"][number],
) => {
  if (block.type === "table") return "[table]";
  if (block.type !== "paragraph") return block.type;
  return block.content
    .flatMap((node) =>
      node.type === "run"
        ? node.content.flatMap((leaf) =>
            leaf.type === "text" ? [leaf.text] : [],
          )
        : [],
    )
    .join("");
};

/** Block texts, a table as one entry. */
const shape = (reviewer: FolioDocxReviewer) =>
  reviewer.toDocument().package.document.content.map(blockText);

test.each(["direct", "tracked-changes"] as const)(
  "the last paragraph after a table loses its words and keeps its mark (%s)",
  async (mode) => {
    const reviewer = await open(
      fromMarkdown("Opening words.\n\nMiddle words.\n\nClosing words."),
    );
    const [, middle, closing] = reviewer.snapshot().blocks;
    if (middle === undefined || closing === undefined)
      throw new Error("the fixture's blocks are missing");
    expect(
      reviewer.applyDocumentOperations(
        batch("direct", [
          { id: "table", type: "insertTable", blockId: middle.id, rows: ROWS },
        ]),
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      ).skipped,
    ).toEqual([]);
    const deleted = reviewer.applyDocumentOperations(
      batch(mode, [{ id: "delete", type: "deleteBlock", blockId: closing.id }]),
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(deleted.skipped).toEqual([]);
    reviewer.acceptAll();
    expect(shape(reviewer)).toEqual([
      "Opening words.",
      "Middle words.",
      "[table]",
      "",
    ]);
  },
);

test.each(["direct", "tracked-changes"] as const)(
  "a table the batch puts before the deleted last paragraph keeps the paragraph before it whole (%s)",
  async (mode) => {
    const reviewer = await open(
      fromMarkdown("Opening words.\n\nMiddle words.\n\nClosing words."),
    );
    const [, middle, closing] = reviewer.snapshot().blocks;
    if (middle === undefined || closing === undefined)
      throw new Error("the fixture's blocks are missing");
    const result = reviewer.applyDocumentOperations(
      batch(mode, [
        { id: "table", type: "insertTable", blockId: middle.id, rows: ROWS },
        { id: "delete", type: "deleteBlock", blockId: closing.id },
      ]),
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.skipped).toEqual([]);
    reviewer.acceptAll();
    expect(shape(reviewer)).toEqual([
      "Opening words.",
      "Middle words.",
      "[table]",
      "",
    ]);
  },
);

test("a paragraph before a table whose mark is a pending insertion keeps the mark", async () => {
  const document = fromMarkdown(
    "Opening words.\n\nInserted break.\n\nClosing.",
  );
  const inserted = document.package.document.content[1];
  if (inserted?.type !== "paragraph") throw new Error("no paragraph");
  inserted.pPrMark = {
    kind: "ins",
    info: { id: 7, author: "Earlier Reviewer", date: "2026-01-01T00:00:00Z" },
  };
  const reviewer = await open(document);
  const [, paragraph] = reviewer.snapshot().blocks;
  if (paragraph === undefined) throw new Error("no paragraph");
  expect(
    reviewer.applyDocumentOperations(
      batch("direct", [
        { id: "table", type: "insertTable", blockId: paragraph.id, rows: ROWS },
      ]),
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    ).skipped,
  ).toEqual([]);
  const deleted = reviewer.applyDocumentOperations(
    batch("tracked-changes", [
      { id: "delete", type: "deleteBlock", blockId: paragraph.id },
    ]),
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(deleted.skipped).toEqual([]);
  const target = reviewer
    .toDocument()
    .package.document.content.find(
      (block) =>
        block.type === "paragraph" &&
        block.paraId?.toUpperCase() === paragraph.id.toUpperCase(),
    );
  expect(target?.type === "paragraph" && target.pPrMark?.kind).toBe("ins");
  reviewer.rejectAll();
  expect(shape(reviewer)).toEqual(["Opening words.", "[table]", "Closing."]);
});

test.each([
  ["direct", "standing"],
  ["tracked-changes", "standing"],
  ["direct", "same batch"],
  ["tracked-changes", "same batch"],
] as const)(
  "a paragraph between two tables keeps its mark and loses its words (%s, table before it %s)",
  async (mode, before) => {
    const reviewer = await open(
      fromMarkdown("Opening words.\n\nBetween words.\n\nClosing."),
    );
    const [opening, between] = reviewer.snapshot().blocks;
    if (opening === undefined || between === undefined)
      throw new Error("the fixture's blocks are missing");
    const after: FolioDocumentOperation = {
      id: "after",
      type: "insertTable",
      blockId: between.id,
      rows: ROWS,
    };
    const preceding: FolioDocumentOperation = {
      id: "before",
      type: "insertTable",
      blockId: opening.id,
      rows: ROWS,
    };
    const standing = before === "standing" ? [after, preceding] : [after];
    expect(
      reviewer.applyDocumentOperations(batch("direct", standing), {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
      }).skipped,
    ).toEqual([]);
    const deleted = reviewer.applyDocumentOperations(
      batch(mode, [
        ...(before === "standing" ? [] : [preceding]),
        { id: "delete", type: "deleteBlock", blockId: between.id },
      ]),
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(deleted.skipped).toEqual([]);
    const pending = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
      { author: "Editor", session: "canonical" },
    );
    pending.rejectAll();
    let rejected = ["Opening words.", "[table]", "", "[table]", "Closing."];
    if (mode === "tracked-changes")
      rejected =
        before === "standing"
          ? [
              "Opening words.",
              "[table]",
              "Between words.",
              "[table]",
              "Closing.",
            ]
          : ["Opening words.", "Between words.", "[table]", "Closing."];
    expect(shape(pending)).toEqual(rejected);
    reviewer.acceptAll();
    expect(shape(reviewer)).toEqual([
      "Opening words.",
      "[table]",
      "",
      "[table]",
      "Closing.",
    ]);
  },
);

test.each(
  (["canonical"] as const).flatMap((session) =>
    (["direct", "tracked-changes"] as const).flatMap((mode) =>
      (["Between words.", ""] as const).map(
        (text) => [session, mode, text] as const,
      ),
    ),
  ),
)(
  "a paragraph between two tables goes whole when the batch deletes the table after it first (%s, %s, text %p)",
  async (session, mode, text) => {
    const source = await buildBodySequenceDocx([
      { kind: "paragraph", text: "Opening words." },
      { kind: "table", rows: [["Before row"]] },
      { kind: "paragraph", text },
      { kind: "table", rows: [["After row"]] },
      { kind: "paragraph", text: "Closing." },
    ]);
    const reviewer = await FolioDocxReviewer.fromBuffer(source, {
      author: "Editor",
      session,
    });
    const blocks = reviewer.snapshot().blocks;
    const between = blocks.find((block) => !block.table && block.text === text);
    const table = blocks.find((block) => block.text === "After row");
    if (between === undefined || table === undefined)
      throw new Error("the fixture's blocks are missing");
    const original = shape(reviewer);
    const originalBody = reviewer.toDocument().package.document.content;
    const kept = ["Opening words.", "[table]", "Closing."];
    const deleted = reviewer.applyDocumentOperations(
      batch(mode, [
        { id: "table", type: "deleteTable", blockId: table.id },
        { id: "delete", type: "deleteBlock", blockId: between.id },
      ]),
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(deleted.skipped).toEqual([]);
    const saved = await reviewer.toBuffer();
    if (mode === "direct") expect(shape(reviewer)).toEqual(kept);
    else {
      const rejected = await FolioDocxReviewer.fromBuffer(saved, {
        author: "Editor",
        session,
      });
      rejected.rejectAll();
      expect(shape(rejected)).toEqual(original);
      const accepted = await FolioDocxReviewer.fromBuffer(saved, {
        author: "Editor",
        session,
      });
      accepted.acceptAll();
      expect(shape(accepted)).toEqual(kept);
    }
    if (deleted.undoHandle === undefined)
      throw new Error("the batch has no undo handle");
    expect(reviewer.undoDocumentOperations(deleted.undoHandle).status).toBe(
      "undone",
    );
    expect(reviewer.toDocument().package.document.content).toEqual(
      originalBody,
    );
  },
);

// Listed first, the paragraph goes while both tables stand: it keeps its mark
// between them, as a call of its own leaves it.
test.each(
  (["direct", "tracked-changes"] as const).flatMap((mode) =>
    (["Between words.", ""] as const).map((text) => [mode, text] as const),
  ),
)(
  "a paragraph between two tables keeps its mark when the batch deletes it before the table after it (%s, text %p)",
  async (mode, text) => {
    const bytes = await buildBodySequenceDocx([
      { kind: "paragraph", text: "Opening words." },
      { kind: "table", rows: [["Before row"]] },
      { kind: "paragraph", text },
      { kind: "table", rows: [["After row"]] },
      { kind: "paragraph", text: "Closing." },
    ]);
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      author: "Editor",
      session: "canonical",
    });
    const { blocks } = reviewer.snapshot();
    const between = blocks.find((block) => !block.table && block.text === text);
    const table = blocks.find((block) => block.text === "After row");
    if (between === undefined || table === undefined)
      throw new Error("the fixture's blocks are missing");
    const operations: FolioDocumentOperation[] = [
      { id: "delete", type: "deleteBlock", blockId: between.id },
      { id: "table", type: "deleteTable", blockId: table.id },
    ];
    reviewer.applyDocumentOperations(batch(mode, operations), {
      snapshot: reviewer.snapshot(),
      undefinedReferences: "refuse",
    });
    reviewer.acceptAll();
    expect(shape(reviewer)).toEqual([
      "Opening words.",
      "[table]",
      "",
      "Closing.",
    ]);
    await expectBatchEqualsReplay({ bytes, mode, operations });
  },
);

test.each(["all", "refused", "nested", "added", "existing review"] as const)(
  "a divider uses the rows the batch actually removes (%s)",
  async (scenario) => {
    const document = fromMarkdown(
      "Alpha.\n\nDivider.\n\n| Header |\n| --- |\n| Body |\n\nOmega.",
    );
    if (scenario === "nested") {
      const inner = fromMarkdown(
        "| Nested header |\n| --- |\n| Nested body |",
      ).package.document.content.find(({ type }) => type === "table");
      const outer = document.package.document.content.find(
        ({ type }) => type === "table",
      );
      if (inner?.type !== "table" || outer?.type !== "table")
        throw new Error("The fixture has no tables");
      const cell = outer.rows.at(0)?.cells.at(0);
      if (cell === undefined) throw new Error("The fixture has no outer cell");
      cell.content.unshift(inner);
    }
    const reviewer = await open(document);
    const blocks = reviewer.snapshot().blocks;
    const blockId = (text: string): string => {
      const found = blocks.find((block) => block.text === text);
      if (!found) throw new Error(`The fixture has no block "${text}"`);
      return found.id;
    };
    const rowDeletes: FolioDocumentOperation[] = (
      scenario === "nested"
        ? ["Nested header", "Nested body"]
        : ["Header", "Body"]
    ).map((text, index) => {
      const id = `delete-row-${index}`;
      const type = "deleteTableRow";
      const anchor = blockId(text);
      if (scenario === "refused" && index === 0)
        return {
          id,
          type,
          blockId: anchor,
          precondition: { blockContentHash: STALE_CONTENT_HASH },
        };
      return { id, type, blockId: anchor };
    });
    if (scenario === "existing review")
      expect(
        reviewer.applyDocumentOperations(
          batch("tracked-changes", rowDeletes.splice(0, 1)),
          { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
        ).skipped,
      ).toEqual([]);
    const insertRows: FolioDocumentOperation[] =
      scenario === "added"
        ? [
            {
              id: "keep-row",
              type: "insertTableRow",
              blockId: blockId("Body"),
              cellTexts: ["Replacement row"],
            },
          ]
        : [];
    const result = reviewer.applyDocumentOperations(
      batch("tracked-changes", [
        {
          id: "insert-left",
          type: "insertTable",
          blockId: blockId("Alpha."),
          rows: ROWS,
        },
        ...rowDeletes,
        ...insertRows,
        {
          id: "delete-divider",
          type: "deleteBlock",
          blockId: blockId("Divider."),
        },
      ]),
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual(
      scenario === "refused"
        ? [{ id: "delete-row-0", reason: "preconditionFailed" }]
        : [],
    );
    reviewer.acceptAll();
    expect(shape(reviewer)).toEqual(
      scenario === "all" || scenario === "existing review"
        ? ["Alpha.", "[table]", "Omega."]
        : ["Alpha.", "[table]", "", "[table]", "Omega."],
    );
  },
);

test.each(["table", "rows", "locked row"] as const)(
  "direct deletion keeps the divider only when the right table survives (%s)",
  async (removal) => {
    const document = fromMarkdown(
      "Alpha.\n\nDivider.\n\n| Header |\n| --- |\n| Body |\n\nOmega.",
    );
    if (removal === "locked row") {
      const table = document.package.document.content.find(
        ({ type }) => type === "table",
      );
      if (table?.type !== "table") throw new Error("Missing table");
      const header = table.rows.at(0)?.cells.at(0)?.content.at(0);
      if (header?.type !== "paragraph") throw new Error("Missing header");
      header.content = [
        {
          type: "inlineSdt",
          properties: { sdtType: "richText", id: 7, lock: "sdtContentLocked" },
          content: header.content.filter(({ type }) => type === "run"),
        },
      ];
    }
    const reviewer = await open(document);
    const blocks = reviewer.snapshot().blocks;
    const blockId = (text: string): string => {
      const block = blocks.find((candidate) => candidate.text === text);
      if (block === undefined) throw new Error(`Missing block ${text}`);
      return block.id;
    };
    const header = blockId("Header");
    const removals: FolioDocumentOperation[] =
      removal === "table"
        ? [{ id: "remove-right", type: "deleteTable", blockId: header }]
        : [
            { id: "remove-header", type: "deleteTableRow", blockId: header },
            {
              id: "remove-body",
              type: "deleteTableRow",
              blockId: blockId("Body"),
            },
          ];
    const result = reviewer.applyDocumentOperations(
      batch("direct", [
        {
          id: "insert-left",
          type: "insertTable",
          blockId: blockId("Alpha."),
          rows: ROWS,
        },
        ...removals,
        {
          id: "remove-divider",
          type: "deleteBlock",
          blockId: blockId("Divider."),
        },
      ]),
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.skipped.map(({ id }) => id)).toEqual(
      removal === "locked row" ? ["remove-header"] : [],
    );
    expect(shape(reviewer)).toEqual(
      removal === "locked row"
        ? ["Alpha.", "[table]", "", "[table]", "Omega."]
        : ["Alpha.", "[table]", "Omega."],
    );
  },
);
