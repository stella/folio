import assert from "node:assert/strict";
import { test } from "node:test";

import {
  openReviewer,
  plainDocument,
  type ReviewerEngine,
} from "../support/documents.ts";
import {
  compareWithModel,
  expectOperation,
  modelOf,
  type Row,
  rowsOf,
} from "../support/oracle.ts";

const ENGINES = ["canonical"] as const satisfies readonly ReviewerEngine[];

const row = (index: number): Row => ({
  id: `block-${index}`,
  text: `Block ${index}`,
  kind: "paragraph",
});

type MergeSkipsDeletedBlocksOptions = {
  count: number;
  deleted: number;
  followingTable?: boolean;
  engine?: ReviewerEngine;
};

/**
 * A merge across the paragraphs its batch deletes joins the next surviving
 * paragraph. Before a table, the legacy engine stops the join at the table;
 * the canonical engine runs the words into its first cell (D1).
 */
const assertMergeSkipsDeletedBlocks = ({
  count,
  deleted,
  followingTable = false,
  engine,
}: MergeSkipsDeletedBlocksOptions) => {
  const rows: Row[] = Array.from({ length: count }, (_, index) => row(index));
  if (followingTable) {
    rows.push({
      ...row(count),
      table: {
        outerTableIndex: 0,
        tableIndex: 0,
        rowIndex: 0,
        cellIndex: 0,
        gridColumnIndex: 0,
        columnSpan: 1,
        rowSpan: 1,
      },
    });
  }
  const model = modelOf(rows);
  if (engine !== undefined) model.engine = engine;
  const first = rows.at(0);
  assert.ok(first);
  expectOperation(model, {
    id: "merge",
    type: "mergeBlockWithNext",
    blockId: first.id,
    separator: " ",
  });
  for (const removed of rows.slice(1, deleted + 1)) {
    expectOperation(model, {
      id: `delete-${removed.id}`,
      type: "deleteBlock",
      blockId: removed.id,
    });
  }
  const survivor = rows.at(deleted + 1);
  if (survivor?.table !== undefined && model.engine === "canonical") {
    const runIn = [
      { ...survivor, text: `Block 0 ${survivor.text}` },
      ...rows.slice(deleted + 2),
    ];
    assert.deepEqual(compareWithModel(model, runIn), []);
    return;
  }
  const joinsSurvivor = survivor !== undefined && survivor.table === undefined;
  const actual = [
    {
      ...first,
      text: joinsSurvivor
        ? `Block 0 ${survivor.text}`
        : `Block 0${survivor ? " " : ""}`,
    },
    ...rows.slice(deleted + (joinsSurvivor ? 2 : 1)),
  ];
  assert.deepEqual(compareWithModel(model, actual), []);
};

for (const seed of [
  2146507783, 1809931145, 1809931025, 1809931181, 1101252716, 1101252706,
]) {
  test(`seed ${seed}: a merge crosses blocks deleted by its batch`, () => {
    assertMergeSkipsDeletedBlocks({ count: 4, deleted: 1 + (seed % 2) });
  });
}

for (const engine of ENGINES) {
  test(`merge/delete oracle property covers every following deletion span (${engine})`, () => {
    for (let count = 2; count <= 12; count++) {
      for (let deleted = 1; deleted < count; deleted++) {
        assertMergeSkipsDeletedBlocks({ count, deleted, engine });
        assertMergeSkipsDeletedBlocks({
          count,
          deleted,
          followingTable: true,
          engine,
        });
      }
    }
  });

  test(`merge whose next surviving block is a table cell keeps the separator (${engine})`, () => {
    assertMergeSkipsDeletedBlocks({
      count: 2,
      deleted: 1,
      followingTable: true,
      engine,
    });
  });
}

const textsOf = (texts: string[], prefix = "block"): Row[] =>
  texts.map((text, index) => ({
    id: `${prefix}-${index}`,
    text,
    kind: "paragraph",
  }));

test("a merge across a deleted paragraph runs into the first cell of an inserted table on canonical", () => {
  const rows = textsOf(["Block 0", "Block 1"]);
  const model = modelOf(rows);
  model.mode = "tracked-changes";
  const [first, second] = rows;
  assert.ok(first && second);
  expectOperation(model, {
    id: "table",
    type: "insertTable",
    blockId: second.id,
    rows: [["Term", "Value"]],
  });
  expectOperation(model, {
    id: "merge",
    type: "mergeBlockWithNext",
    blockId: first.id,
    separator: " ",
  });
  expectOperation(model, {
    id: "delete",
    type: "deleteBlock",
    blockId: second.id,
  });
  const cells = textsOf(["Term", "Value"], "cell");
  assert.deepEqual(
    compareWithModel(model, [
      { ...first, text: "Block 0 Term" },
      ...cells.slice(1),
    ]),
    [],
  );
  assert.notDeepEqual(
    compareWithModel(model, [{ ...first, text: "Block 0 " }, ...cells]),
    [],
  );
});

test("a merge into a last paragraph whose words are pending deletions writes the separator, as directly", () => {
  const rows = textsOf(["Block 0", ""]);
  const [first, last] = rows;
  assert.ok(first && last);
  const merged = (deletedContentIds: ReadonlySet<string>) => {
    const model = modelOf(rows, rows, {
      type: "marked",
      ids: new Set(),
      emptyIds: new Set(),
      deletedContentIds,
    });
    model.mode = "tracked-changes";
    expectOperation(model, {
      id: "merge",
      type: "mergeBlockWithNext",
      blockId: first.id,
      separator: " ",
    });
    return model;
  };
  const actual = (text: string) => [{ ...first, text }];
  // Accepting keeps the last paragraph, emptied: the merge meets it as the
  // direct merge of the accepted paragraphs does, separator and all.
  assert.deepEqual(
    compareWithModel(merged(new Set([last.id])), actual("Block 0 ")),
    [],
  );
  assert.notDeepEqual(
    compareWithModel(merged(new Set([last.id])), actual("Block 0")),
    [],
  );
  // So does a blank paragraph of its own.
  assert.deepEqual(compareWithModel(merged(new Set()), actual("Block 0 ")), []);
});

for (const engine of ENGINES)
  test(`a merge across a deleted story paragraph before a table keeps the separator (${engine})`, () => {
    const rows: Row[] = [
      ...textsOf(["Block 0", "Block 1"]),
      {
        id: "cell-0",
        text: "Term",
        kind: "paragraph",
        table: {
          outerTableIndex: 0,
          tableIndex: 0,
          rowIndex: 0,
          cellIndex: 0,
          gridColumnIndex: 0,
          columnSpan: 1,
          rowSpan: 1,
        },
      },
    ];
    const [first, second, cell] = rows;
    assert.ok(first && second && cell);
    const model = modelOf(rows);
    model.engine = engine;
    model.mode = "tracked-changes";
    // The table follows the paragraph in the story, so the paragraph does not
    // end it: deleting it removes it. The legacy engine stops the join before
    // the table; the canonical one runs it into the first cell (D1).
    expectOperation(model, {
      id: "delete",
      type: "deleteBlock",
      blockId: second.id,
    });
    expectOperation(model, {
      id: "merge",
      type: "mergeBlockWithNext",
      blockId: first.id,
      separator: " ",
    });
    if (engine === "canonical") {
      assert.deepEqual(
        compareWithModel(model, [{ ...cell, text: "Block 0 Term" }]),
        [],
      );
      return;
    }
    assert.deepEqual(
      compareWithModel(model, [{ ...first, text: "Block 0 " }, cell]),
      [],
    );
    assert.notDeepEqual(
      compareWithModel(model, [{ ...first, text: "Block 0" }, cell]),
      [],
    );
  });

test("a pending join's source does not follow the last paragraph of its story", () => {
  // Accepted, the source's words run into `joined`; the model lists the
  // live-only source after every row.
  const rows = textsOf(["Head Block 0", "Block 1", ""]);
  const [joined, middle, last] = rows;
  assert.ok(joined && middle && last);
  const live: Row[] = [
    { id: "source", text: "Head ", kind: "paragraph" },
    { ...joined, text: "Block 0" },
    middle,
    last,
  ];
  const model = modelOf(rows, live, {
    type: "marked",
    ids: new Set(["source"]),
    emptyIds: new Set(),
    deletedContentIds: new Set([last.id]),
  });
  model.mode = "tracked-changes";
  expectOperation(model, {
    id: "merge",
    type: "mergeBlockWithNext",
    blockId: middle.id,
    separator: " ",
  });
  // The emptied last paragraph stays once accepted, so the merge writes its
  // separator before it, as directly.
  assert.deepEqual(
    compareWithModel(model, [joined, { ...middle, text: "Block 1 " }]),
    [],
  );
  assert.notDeepEqual(compareWithModel(model, [joined, middle]), []);
});

test("an empty pending-deleted paragraph shares a gap in suggested mode, while a non-empty one still parts it", () => {
  const rows: Row[] = [
    { id: "A", text: "Terms", kind: "paragraph" },
    { id: "M", text: "", kind: "paragraph" },
    { id: "B", text: "Body", kind: "paragraph" },
  ];
  const ops = [
    { id: "first", type: "insertBeforeBlock", blockId: "B", text: "First." },
    { id: "second", type: "insertAfterBlock", blockId: "A", text: "Second." },
  ] as const;

  // Empty pending-deleted M (no deleted words left): shares one gap in request order.
  const emptyModel = modelOf(rows, rows, {
    type: "live",
    markDeletedIds: new Set(["M"]),
    deletedContentIds: new Set(),
    markInsertedIds: new Set(),
    goWhole: new Set(["M"]),
  });
  emptyModel.mode = "suggested";
  emptyModel.listed = [...ops];
  for (const op of ops) {
    emptyModel.replaying = op.id;
    expectOperation(emptyModel, op);
  }
  const requestOrder = textsOf(["Terms", "First.", "Second.", "", "Body"]);
  const swappedOrder = textsOf(["Terms", "Second.", "First.", "", "Body"]);
  assert.deepEqual(compareWithModel(emptyModel, requestOrder), []);
  // Negative 1: wrong order in a shared gap stays red.
  assert.notDeepEqual(compareWithModel(emptyModel, swappedOrder), []);

  // Negative 2: non-empty pending-deleted M (still holds deleted words) parts the gap.
  const nonEmptyModel = modelOf(rows, rows, {
    type: "live",
    markDeletedIds: new Set(["M"]),
    deletedContentIds: new Set(["M"]),
    markInsertedIds: new Set(),
    goWhole: new Set(["M"]),
  });
  nonEmptyModel.mode = "suggested";
  nonEmptyModel.listed = [...ops];
  for (const op of ops) {
    nonEmptyModel.replaying = op.id;
    expectOperation(nonEmptyModel, op);
  }
  // Parted gap puts insertAfter(A) before M and insertBefore(B) after M (Second. before First.).
  assert.deepEqual(compareWithModel(nonEmptyModel, swappedOrder), []);
  assert.notDeepEqual(compareWithModel(nonEmptyModel, requestOrder), []);

  // Negative 3: omitted deletedContentIds (unknown) must not loosen the check.
  const unknownModel = modelOf(rows, rows, {
    type: "live",
    markDeletedIds: new Set(["M"]),
    markInsertedIds: new Set(),
    goWhole: new Set(["M"]),
  });
  unknownModel.mode = "suggested";
  unknownModel.listed = [...ops];
  for (const op of ops) {
    unknownModel.replaying = op.id;
    expectOperation(unknownModel, op);
  }
  assert.deepEqual(compareWithModel(unknownModel, swappedOrder), []);
  assert.notDeepEqual(compareWithModel(unknownModel, requestOrder), []);
});

test("a signature table after a pending-deleted paragraph in suggested mode follows pastEmptyJoin only when emptied", async () => {
  // Case 1: M truly emptied (text deletion accepted, only mark pending deletion).
  // Real product (canonicalPublicOperations.ts besidePendingJoin) puts the
  // signature table behind the next paragraph; oracle matches.
  const emptied = await openReviewer(await plainDocument());
  const [first, middle, third] = emptied.getContent();
  assert.ok(first && middle && third);
  emptied.applyOperations(
    [{ id: "del-m", type: "deleteBlock", blockId: middle.id }],
    {
      snapshot: emptied.snapshot(),
      mode: "suggested",
      undefinedReferences: "refuse",
    },
  );
  for (const change of emptied.getChanges()) {
    if (change.type === "deletion" && change.text.length > 0) {
      emptied.acceptChange(change.id);
    }
  }
  const preEmptied = rowsOf(emptied);
  const op = {
    id: "sig-real",
    type: "insertSignatureTable" as const,
    blockId: middle.id,
    position: "after" as const,
    parties: [{ name: "Party", signatories: [] }],
  };
  const emptiedModel = modelOf(preEmptied, preEmptied, {
    type: "live",
    markDeletedIds: new Set([middle.id]),
    deletedContentIds: new Set(),
    markInsertedIds: new Set(),
    goWhole: new Set([middle.id]),
  });
  emptiedModel.mode = "suggested";
  emptiedModel.listed = [op];
  emptiedModel.replaying = op.id;
  expectOperation(emptiedModel, op);

  const appliedEmptied = emptied.applyOperations([op], {
    snapshot: emptied.snapshot(),
    mode: "suggested",
    undefinedReferences: "refuse",
  });
  assert.deepEqual(
    appliedEmptied.applied.map((entry) => entry.id),
    [op.id],
  );
  const afterEmptied = rowsOf(emptied);
  assert.deepEqual(compareWithModel(emptiedModel, afterEmptied), []);
  const tableRowsEmptied = afterEmptied.filter(
    (entry) => entry.table !== undefined,
  );
  const emptiedTableIdx = afterEmptied.findIndex(
    (entry) => entry.table !== undefined,
  );
  const emptiedThirdIdx = afterEmptied.findIndex(
    (entry) => entry.id === third.id,
  );
  assert.ok(emptiedThirdIdx > 0 && emptiedTableIdx > emptiedThirdIdx);

  // Negative 1: placing the signature table before third turns red when M is emptied.
  const withoutEmptiedTable = afterEmptied.filter(
    (entry) => entry.table === undefined,
  );
  const thirdPosEmptied = withoutEmptiedTable.findIndex(
    (entry) => entry.id === third.id,
  );
  const beforeThird = [
    ...withoutEmptiedTable.slice(0, thirdPosEmptied),
    ...tableRowsEmptied,
    ...withoutEmptiedTable.slice(thirdPosEmptied),
  ];
  assert.notDeepEqual(compareWithModel(emptiedModel, beforeThird), []);

  // Case 2: M still holds deleted words (acceptSuggestion only promotes to tracked).
  // Real product puts the signature table between M and third; oracle matches.
  const withWords = await openReviewer(await plainDocument());
  withWords.applyOperations(
    [{ id: "del-m", type: "deleteBlock", blockId: middle.id }],
    {
      snapshot: withWords.snapshot(),
      mode: "suggested",
      undefinedReferences: "refuse",
    },
  );
  assert.equal(withWords.acceptSuggestion("del-m"), true);
  const preWithWords = rowsOf(withWords);
  const withWordsModel = modelOf(preWithWords, preWithWords, {
    type: "live",
    markDeletedIds: new Set([middle.id]),
    deletedContentIds: new Set([middle.id]),
    markInsertedIds: new Set(),
    goWhole: new Set([middle.id]),
  });
  withWordsModel.mode = "suggested";
  withWordsModel.listed = [op];
  withWordsModel.replaying = op.id;
  expectOperation(withWordsModel, op);

  const appliedWithWords = withWords.applyOperations([op], {
    snapshot: withWords.snapshot(),
    mode: "suggested",
    undefinedReferences: "refuse",
  });
  assert.deepEqual(
    appliedWithWords.applied.map((entry) => entry.id),
    [op.id],
  );
  const afterWithWords = rowsOf(withWords);
  assert.deepEqual(compareWithModel(withWordsModel, afterWithWords), []);
  const tableRowsWithWords = afterWithWords.filter(
    (entry) => entry.table !== undefined,
  );
  const withWordsTableIdx = afterWithWords.findIndex(
    (entry) => entry.table !== undefined,
  );
  const withWordsThirdIdx = afterWithWords.findIndex(
    (entry) => entry.id === third.id,
  );
  assert.ok(withWordsTableIdx > 0 && withWordsTableIdx < withWordsThirdIdx);

  // Negative 2: placing the signature table behind third turns red when M still holds deleted words.
  const withoutWordsTable = afterWithWords.filter(
    (entry) => entry.table === undefined,
  );
  const thirdPosWords = withoutWordsTable.findIndex(
    (entry) => entry.id === third.id,
  );
  const behindThird = [
    ...withoutWordsTable.slice(0, thirdPosWords + 1),
    ...tableRowsWithWords,
    ...withoutWordsTable.slice(thirdPosWords + 1),
  ];
  assert.notDeepEqual(compareWithModel(withWordsModel, behindThird), []);
});
