import assert from "node:assert/strict";
import { test } from "node:test";

import {
  pendingJoinTargets,
  sequentialGroups,
} from "../support/batch-replay-order.ts";
import {
  openReviewer,
  plainDocument,
  type ReviewerEngine,
} from "../support/documents.ts";
import {
  capture,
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

test("an emptied pending-deleted paragraph separated from the next live paragraph by deleted words does not cross it", async () => {
  const pre: Row[] = [{ id: "C", text: "Third.", kind: "paragraph" }];
  const live: Row[] = [
    { id: "A", text: "", kind: "paragraph" },
    { id: "D", text: "", kind: "paragraph" },
    { id: "C", text: "Third.", kind: "paragraph" },
  ];
  const afterA = {
    id: "after-a",
    type: "insertAfterBlock",
    blockId: "A",
    text: "New.",
  } as const;
  const model = modelOf(pre, live, {
    type: "marked",
    ids: new Set(["A", "D"]),
    emptyIds: new Set(["A"]),
    deletedContentIds: new Set(["D"]),
  });
  model.mode = "tracked-changes";
  model.listed = [afterA];
  model.replaying = afterA.id;
  expectOperation(model, afterA);

  // Green: New. stays before C (beside A).
  assert.deepEqual(compareWithModel(model, textsOf(["New.", "Third."])), []);
  // Red: leaping past D and C puts New. after Third.
  assert.notDeepEqual(compareWithModel(model, textsOf(["Third.", "New."])), []);

  // Also verify against the real product: emptied A, deleted-words D, live C.
  const reviewer = await openReviewer(await plainDocument());
  const [first, second, third] = reviewer.getContent();
  assert.ok(first && second && third);
  reviewer.applyOperations(
    [{ id: "del-a", type: "deleteBlock", blockId: first.id }],
    {
      snapshot: reviewer.snapshot(),
      mode: "tracked-changes",
      undefinedReferences: "refuse",
    },
  );
  for (const ch of reviewer.getChanges()) {
    if (ch.type === "deletion" && ch.text.length > 0) {
      reviewer.acceptChange(ch.id);
    }
  }
  reviewer.applyOperations(
    [{ id: "del-d", type: "deleteBlock", blockId: second.id }],
    {
      snapshot: reviewer.snapshot(),
      mode: "tracked-changes",
      undefinedReferences: "refuse",
    },
  );
  const res = reviewer.applyOperations(
    [
      {
        id: "real-after-a",
        type: "insertAfterBlock",
        blockId: first.id,
        text: "New.",
      },
    ],
    {
      snapshot: reviewer.snapshot(),
      mode: "tracked-changes",
      undefinedReferences: "refuse",
    },
  );
  assert.deepEqual(
    res.applied.map((entry) => entry.id),
    ["real-after-a"],
  );
  const liveTexts = rowsOf(reviewer).map((entry) => entry.text);
  assert.ok(
    liveTexts.indexOf("New.") > 0 &&
      liveTexts.indexOf("New.") < liveTexts.indexOf(third.text),
  );
});

test("live non-text content (page break) before E crosses D in oracle and batch-replay-order", () => {
  const pre: Row[] = [{ id: "L", text: "L", kind: "paragraph" }];
  const live: Row[] = [
    { id: "PB", text: "", kind: "paragraph" },
    { id: "E", text: "", kind: "paragraph" },
    { id: "D", text: "", kind: "paragraph" },
    { id: "L", text: "L", kind: "paragraph" },
  ];
  const markDeleted = new Set(["PB", "E", "D"]);
  const emptyIds = new Set(["E"]);
  const deletedContentIds = new Set(["D"]);

  const replay = (
    ops: readonly (
      | { id: string; type: "insertAfterBlock"; blockId: string; text: string }
      | { id: string; type: "insertBeforeBlock"; blockId: string; text: string }
    )[],
  ) => {
    const model = modelOf(pre, live, {
      type: "marked",
      ids: markDeleted,
      emptyIds,
      deletedContentIds,
    });
    model.mode = "tracked-changes";
    const ordered = sequentialGroups({
      applied: ops,
      preRows: pre,
      liveRows: live,
      mode: "tracked-changes",
      joinsInto: pendingJoinTargets({
        rows: live,
        markDeleted,
        wordsDeleted: deletedContentIds,
        emptyIds,
      }),
    }).flat();
    model.listed = [...ops];
    for (const op of ordered) {
      model.replaying = op.id;
      expectOperation(model, op);
    }
    return model;
  };

  // 1. after E -> L, n0 (n0, L is red).
  const afterE = replay([
    { id: "n0", type: "insertAfterBlock", blockId: "E", text: "n0" },
  ]);
  assert.deepEqual(compareWithModel(afterE, textsOf(["L", "n0"])), []);
  assert.notDeepEqual(compareWithModel(afterE, textsOf(["n0", "L"])), []);

  // 2. after L (n0) and after E (n1) -> L, n0, n1 (n1, L, n0 is red).
  const afterLAndE = replay([
    { id: "n0", type: "insertAfterBlock", blockId: "L", text: "n0" },
    { id: "n1", type: "insertAfterBlock", blockId: "E", text: "n1" },
  ]);
  assert.deepEqual(
    compareWithModel(afterLAndE, textsOf(["L", "n0", "n1"])),
    [],
  );
  assert.notDeepEqual(
    compareWithModel(afterLAndE, textsOf(["n1", "L", "n0"])),
    [],
  );

  // 3. before L (n0) and before PB (n1) -> n0, n1, L (n1, n0, L is red).
  const beforeLAndPb = replay([
    { id: "n0", type: "insertBeforeBlock", blockId: "L", text: "n0" },
    { id: "n1", type: "insertBeforeBlock", blockId: "PB", text: "n1" },
  ]);
  assert.deepEqual(
    compareWithModel(beforeLAndPb, textsOf(["n0", "n1", "L"])),
    [],
  );
  assert.notDeepEqual(
    compareWithModel(beforeLAndPb, textsOf(["n1", "n0", "L"])),
    [],
  );
});

test("[E, page break, L]: before L crosses live page break to share the gap before E", () => {
  const pre: Row[] = [{ id: "L", text: "L", kind: "paragraph" }];
  const live: Row[] = [
    { id: "E", text: "", kind: "paragraph" },
    { id: "PB", text: "", kind: "paragraph" },
    { id: "L", text: "L", kind: "paragraph" },
  ];
  const markDeleted = new Set(["E", "PB"]);
  const emptyIds = new Set(["E"]);
  const deletedContentIds = new Set<string>();
  const ops = [
    { id: "n0", type: "insertBeforeBlock", blockId: "L", text: "n0" },
    { id: "n1", type: "insertBeforeBlock", blockId: "E", text: "n1" },
  ] as const;

  const model = modelOf(pre, live, {
    type: "marked",
    ids: markDeleted,
    emptyIds,
    deletedContentIds,
  });
  model.mode = "tracked-changes";
  const ordered = sequentialGroups({
    applied: ops,
    preRows: pre,
    liveRows: live,
    mode: "tracked-changes",
    joinsInto: pendingJoinTargets({
      rows: live,
      markDeleted,
      wordsDeleted: deletedContentIds,
      emptyIds,
    }),
  }).flat();
  model.listed = [...ops];
  for (const op of ordered) {
    model.replaying = op.id;
    expectOperation(model, op);
  }
  // Right result: n0, n1, L. Stopping before L (as 93c973ae1 did) gives n1, n0, L (red).
  assert.deepEqual(compareWithModel(model, textsOf(["n0", "n1", "L"])), []);
  assert.notDeepEqual(compareWithModel(model, textsOf(["n1", "n0", "L"])), []);
});

test("suggested before L in [E, box, L] and [J, box, L] crosses standalone joining text box", () => {
  // (a1) [E, box, L]: n0 crosses box and E to land first; main/91321e1eb order is red.
  const preE: Row[] = [
    { id: "E", text: "", kind: "paragraph" },
    { id: "BOX", text: "Box words.", kind: "paragraph" },
    { id: "L", text: "L", kind: "paragraph" },
  ];
  const op = {
    id: "n0",
    type: "insertBeforeBlock",
    blockId: "L",
    text: "n0",
  } as const;
  const inTextBox = new Set(["BOX"]);
  const modelE = modelOf(
    preE,
    preE,
    {
      type: "live",
      markDeletedIds: new Set(["E"]),
      deletedContentIds: new Set(),
      markInsertedIds: new Set(),
      goWhole: new Set(["E"]),
      joiningTextBoxIds: new Set(["BOX"]),
    },
    inTextBox,
  );
  modelE.inTextBox = inTextBox;
  modelE.mode = "suggested";
  modelE.listed = [op];
  modelE.replaying = op.id;
  expectOperation(modelE, op);
  assert.deepEqual(
    compareWithModel(modelE, textsOf(["n0", "Box words.", "L"])),
    [],
  );
  assert.notDeepEqual(
    compareWithModel(modelE, textsOf(["Box words.", "n0", "L"])),
    [],
  );

  // (a2) [J, box, L]: suggestedBeforePendingJoin skips BOX and sees J's pending join.
  const preJ: Row[] = [
    { id: "J", text: "J", kind: "paragraph" },
    { id: "BOX", text: "Box words.", kind: "paragraph" },
    { id: "L", text: "L", kind: "paragraph" },
  ];
  const modelJ = modelOf(
    preJ,
    preJ,
    {
      type: "live",
      markDeletedIds: new Set(["J"]),
      deletedContentIds: new Set(),
      markInsertedIds: new Set(),
      goWhole: new Set(),
      joiningTextBoxIds: new Set(["BOX"]),
    },
    inTextBox,
  );
  modelJ.inTextBox = inTextBox;
  modelJ.mode = "suggested";
  modelJ.listed = [op];
  modelJ.replaying = op.id;
  expectOperation(modelJ, op);
  assert.ok(modelJ.unmodelled.length > 0);
});

test("tracked [box(del), E, D, L] before L + after E places n1 right after n0 before L", () => {
  const pre: Row[] = [
    { id: "L", text: "L", kind: "paragraph" },
    { id: "BOX", text: "", kind: "paragraph" },
  ];
  const live: Row[] = [
    { id: "BOX", text: "", kind: "paragraph" },
    { id: "E", text: "", kind: "paragraph" },
    { id: "D", text: "", kind: "paragraph" },
    { id: "L", text: "L", kind: "paragraph" },
  ];
  const inTextBox = new Set(["BOX"]);
  const ops = [
    { id: "n0", type: "insertBeforeBlock", blockId: "L", text: "n0" },
    { id: "n1", type: "insertAfterBlock", blockId: "E", text: "n1" },
  ] as const;
  const model = modelOf(
    pre,
    live,
    {
      type: "marked",
      ids: new Set(["HOST", "E", "D"]),
      emptyIds: new Set(["E"]),
      deletedContentIds: new Set(["BOX", "D"]),
      joiningTextBoxIds: new Set(["BOX"]),
    },
    inTextBox,
  );
  model.inTextBox = inTextBox;
  model.mode = "tracked-changes";
  model.listed = [...ops];
  model.replaying = "n0";
  expectOperation(model, ops[0]);
  model.replaying = "n1";
  expectOperation(model, ops[1]);
  assert.deepEqual(compareWithModel(model, textsOf(["n0", "n1", "L"])), []);
  // Wrong orders turn red.
  assert.notDeepEqual(compareWithModel(model, textsOf(["n0", "L", "n1"])), []);
  assert.notDeepEqual(compareWithModel(model, textsOf(["n1", "n0", "L"])), []);
});

test("ranged comment ending in a deleted paragraph goes whole while a live point comment beside it stays live", async () => {
  // Case 1: ranged comment starting in A and ending in deleted B -> B goes whole;
  // insertAfter(B) stays before C (and the old product's placement after C is red).
  {
    const reviewer = await openReviewer(await plainDocument(), "canonical");
    const [first] = rowsOf(reviewer);
    assert.ok(first);
    reviewer.applyOperations(
      [
        {
          id: "cross-comment",
          type: "commentOnBlock",
          blockId: first.id,
          quote: first.text,
          comment: { text: "Spans A to B" },
        },
      ],
      {
        snapshot: reviewer.snapshot(),
        mode: "direct",
        undefinedReferences: "refuse",
      },
    );
    reviewer.applyOperations(
      [
        {
          id: "split-a",
          type: "splitBlock",
          blockId: first.id,
          offset: Math.floor(first.text.length / 2),
        },
      ],
      {
        snapshot: reviewer.snapshot(),
        mode: "direct",
        undefinedReferences: "refuse",
      },
    );
    const [head, tail, next] = rowsOf(reviewer);
    assert.ok(head && tail && next);
    reviewer.applyOperations(
      [{ id: "del-b", type: "deleteBlock", blockId: tail.id }],
      {
        snapshot: reviewer.snapshot(),
        mode: "tracked-changes",
        undefinedReferences: "refuse",
      },
    );
    const pre = await capture(reviewer, "tracked-changes");
    assert.equal(pre.joinSources.type, "marked");
    assert.equal(pre.joinSources.deletedContentIds?.has(tail.id), true);

    const op = {
      id: "ins-after-b",
      type: "insertAfterBlock",
      blockId: tail.id,
      text: "Inserted",
    } as const;
    const res = reviewer.applyOperations([op], {
      snapshot: reviewer.snapshot(),
      mode: "tracked-changes",
      undefinedReferences: "refuse",
    });
    assert.deepEqual(
      res.applied.map((entry) => entry.id),
      ["ins-after-b"],
    );
    const liveTexts = rowsOf(reviewer)
      .map((entry) => entry.text)
      .filter((text) => text.length > 0);
    assert.equal(
      liveTexts.indexOf("Inserted") > liveTexts.indexOf(head.text) &&
        liveTexts.indexOf("Inserted") < liveTexts.indexOf(next.text),
      true,
    );

    const post = await capture(reviewer, "tracked-changes");
    const model = modelOf(pre.rows, pre.liveRows, pre.joinSources);
    model.mode = "tracked-changes";
    model.listed = [op];
    model.replaying = op.id;
    expectOperation(model, op);
    assert.deepEqual(compareWithModel(model, post.rows), []);
    // Old product placed insertAfter(B) after C -> must stay red.
    const insIdx = post.rows.findIndex((r) => r.text === "Inserted");
    assert.ok(insIdx >= 0 && insIdx + 1 < post.rows.length);
    const oldAfterC = [...post.rows];
    const [insRow] = oldAfterC.splice(insIdx, 1);
    assert.ok(insRow !== undefined);
    oldAfterC.splice(insIdx + 1, 0, insRow);
    assert.notDeepEqual(compareWithModel(model, oldAfterC), []);
  }

  // Case 2: ranged comment AND live point comment in the same deleted paragraph B ->
  // the live point comment keeps B alive, so insertAfter(B) goes after C.
  {
    const reviewer = await openReviewer(await plainDocument(), "canonical");
    const [first, second, third] = rowsOf(reviewer);
    assert.ok(first && second && third);
    reviewer.applyOperations(
      [
        {
          id: "ranged-comment",
          type: "commentOnBlock",
          blockId: second.id,
          quote: second.text,
          comment: { text: "Ranged on B" },
        },
      ],
      {
        snapshot: reviewer.snapshot(),
        mode: "tracked-changes",
        undefinedReferences: "refuse",
      },
    );
    reviewer.applyOperations(
      [{ id: "del-b", type: "deleteBlock", blockId: second.id }],
      {
        snapshot: reviewer.snapshot(),
        mode: "tracked-changes",
        undefinedReferences: "refuse",
      },
    );
    reviewer.applyOperations(
      [
        {
          id: "point-comment",
          type: "commentOnBlock",
          blockId: second.id,
          comment: { text: "Point on deleted B" },
        },
      ],
      {
        snapshot: reviewer.snapshot(),
        mode: "tracked-changes",
        undefinedReferences: "refuse",
      },
    );
    const pre = await capture(reviewer, "tracked-changes");
    assert.equal(pre.joinSources.type, "marked");
    assert.equal(pre.joinSources.deletedContentIds?.has(second.id), false);

    const op = {
      id: "ins-after-b",
      type: "insertAfterBlock",
      blockId: second.id,
      text: "Inserted",
    } as const;
    const res = reviewer.applyOperations([op], {
      snapshot: reviewer.snapshot(),
      mode: "tracked-changes",
      undefinedReferences: "refuse",
    });
    assert.deepEqual(
      res.applied.map((entry) => entry.id),
      ["ins-after-b"],
    );
    const liveTexts = rowsOf(reviewer)
      .map((entry) => entry.text)
      .filter((text) => text.length > 0);
    assert.equal(
      liveTexts.indexOf("Inserted") > liveTexts.indexOf(third.text),
      true,
    );

    const post = await capture(reviewer, "tracked-changes");
    const model = modelOf(pre.rows, pre.liveRows, pre.joinSources);
    model.mode = "tracked-changes";
    model.listed = [op];
    model.replaying = op.id;
    expectOperation(model, op);
    assert.deepEqual(compareWithModel(model, post.rows), []);
    const insIdx = post.rows.findIndex((r) => r.text === "Inserted");
    assert.ok(insIdx > 0);
    const wrongBeforeC = [...post.rows];
    const [insRow] = wrongBeforeC.splice(insIdx, 1);
    assert.ok(insRow !== undefined);
    wrongBeforeC.splice(insIdx - 1, 0, insRow);
    assert.notDeepEqual(compareWithModel(model, wrongBeforeC), []);
  }
});
