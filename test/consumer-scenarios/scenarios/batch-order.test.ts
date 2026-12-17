import assert from "node:assert/strict";
import { test } from "node:test";
import { isDeepStrictEqual } from "node:util";

import {
  BATCH_ANNOTATION_KINDS,
  type BatchOrderAddress,
  compareBatchOrder,
  orderBatchOperations,
} from "@stll/docx-core/ops";
import { fromMarkdown } from "@stll/folio-core/markdown";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "@stll/folio-core/server";

import {
  blanksGoingWhole,
  PENDING_JOIN_SOURCES,
  pendingJoinTargets,
  sequentialGroups,
} from "../support/batch-replay-order.ts";
import { openReviewer, packDocument } from "../support/documents.ts";
import {
  expectedFailure,
  type Finding,
  FINDING_SYMPTOMS,
} from "../support/known-issues.ts";
import { restate } from "../support/metamorphic.ts";
import {
  markDeletedIds,
  type Row,
  wordsDeletedIds,
} from "../support/oracle.ts";
import { createParagraphIdentityRemapping } from "../support/paragraph-identity.ts";

const MODES = ["direct", "tracked-changes"] as const;
const ORDERS = [
  [0, 1, 2],
  [0, 2, 1],
  [1, 0, 2],
  [1, 2, 0],
  [2, 0, 1],
  [2, 1, 0],
] as const;

const view = (reviewer: Awaited<ReturnType<typeof openReviewer>>) =>
  reviewer.getContent().map(({ text, styleId, headingLevel }) => ({
    text,
    styleId,
    headingLevel,
  }));

type MixOptions = {
  mode: (typeof MODES)[number];
  order: (typeof ORDERS)[number];
  mirrored: boolean;
  inserted: string;
};

/** Apply a batch and the contract's right-to-left replay to independent copies. */
const compareMix = async ({ mode, order, mirrored, inserted }: MixOptions) => {
  const fixture = await packDocument(
    fromMarkdown(
      ["Alpha.", "Bravo.", "Charlie.", "Delta.", "Echo."].join("\n\n"),
    ),
  );
  const batch = await openReviewer(fixture);
  const sequential = await openReviewer(fixture);
  const rows = batch.getContent() as Row[];
  const block = (index: number) => {
    const found = rows.at(index);
    assert.ok(found);
    return found;
  };
  const mix = (
    mirrored
      ? [
          {
            id: "insert",
            type: "insertAfterBlock",
            blockId: block(2).id,
            text: inserted,
          },
          {
            id: "merge",
            type: "mergeBlockWithNext",
            blockId: block(0).id,
            separator: " ",
          },
          {
            id: "replace",
            type: "replaceBlock",
            blockId: block(3).id,
            text: "Replaced delta.",
          },
        ]
      : [
          {
            id: "insert",
            type: "insertAfterBlock",
            blockId: block(0).id,
            text: inserted,
          },
          {
            id: "merge",
            type: "mergeBlockWithNext",
            blockId: block(2).id,
            separator: " ",
          },
          {
            id: "replace",
            type: "replaceBlock",
            blockId: block(1).id,
            text: "Replaced bravo.",
          },
        ]
  ) satisfies FolioDocumentOperation[];
  const operations = order.flatMap((index) => mix.at(index) ?? []);
  const request = {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode,
    operations,
  } as const;
  const result = batch.applyDocumentOperations(request, {
    undefinedReferences: "refuse",
  });
  assert.deepEqual(result.skipped, []);

  const groups = orderBatchOperations(
    operations.map((operation, inputIndex) => ({ operation, inputIndex })),
    ({ operation, inputIndex }) => {
      const anchor = rows.findIndex(({ id }) => id === operation.blockId);
      const position =
        operation.type === "mergeBlockWithNext" ||
        operation.type === "insertAfterBlock"
          ? anchor + 1
          : anchor;
      return { type: "content" as const, position, rank: 1, inputIndex };
    },
  ).map(({ operation }) => [operation]);
  if (!mirrored && order.join(",") === "0,1,2") {
    assert.deepEqual(
      groups.flat().map(({ id }) => id),
      ["merge", "replace", "insert"],
      "the replay must not hoist the left insertion ahead of right-hand edits",
    );
  }
  for (const group of groups) {
    const replayOperations = group.flatMap(({ id }) =>
      operations.filter((operation) => operation.id === id),
    );
    const replayed = sequential.applyDocumentOperations(
      { ...request, operations: replayOperations },
      { undefinedReferences: "refuse" },
    );
    assert.deepEqual(replayed.skipped, []);
  }
  if (mode === "tracked-changes") {
    batch.acceptAll();
    sequential.acceptAll();
  }
  assert.deepEqual(view(sequential), view(batch));
};

test("pinned adjacent insertion, merge and replacement batches replay from pre-batch positions", async () => {
  // Fuzz seed 1101252753 (run 128 from base seed 1101252625).
  for (const mode of MODES) {
    await compareMix({
      mode,
      order: ORDERS[0],
      mirrored: false,
      inserted: "Added 👍🏽 clause.",
    });
  }
});

test("overlapping insertions and merges replay their applied set in every input order", async () => {
  for (const order of ORDERS) {
    const fixture = await packDocument(
      fromMarkdown("Alpha.\n\nBravo.\n\nCharlie."),
    );
    const batch = await openReviewer(fixture);
    const sequential = await openReviewer(fixture);
    const rows = batch.getContent() as Row[];
    const anchor = rows.at(0);
    assert.ok(anchor);
    const operations: FolioDocumentOperation[] = [
      {
        id: "insert-a",
        type: "insertAfterBlock",
        blockId: anchor.id,
        text: "Inserted A.",
      },
      {
        id: "merge",
        type: "mergeBlockWithNext",
        blockId: anchor.id,
        separator: " ",
      },
      {
        id: "insert-b",
        type: "insertAfterBlock",
        blockId: anchor.id,
        text: "Inserted B.",
      },
    ];
    const ordered = order.flatMap((index) => operations.at(index) ?? []);
    const request = {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "direct" as const,
      operations: ordered,
    };
    const result = batch.applyDocumentOperations(request, {
      undefinedReferences: "refuse",
    });
    const appliedIds = new Set(result.applied.map(({ id }) => id));
    const applied = ordered.filter(({ id }) => appliedIds.has(id));
    // Same-anchor insertion and merge claims overlap. Replay only the
    // operations the real batch accepted, accounting for every request.
    assert.deepEqual(
      [...result.applied, ...result.skipped].map(({ id }) => id).toSorted(),
      ordered.map(({ id }) => id).toSorted(),
    );
    assert.ok(
      result.skipped.every(({ reason }) => reason === "overlappingOperation"),
    );
    const groups = sequentialGroups({
      applied,
      preRows: rows,
      mode: "direct",
    });
    assert.deepEqual(
      groups
        .flat()
        .map(({ id }) => id)
        .toSorted(),
      [...appliedIds].toSorted(),
    );
    if (order === ORDERS[0]) {
      assert.deepEqual(
        result.skipped.map(({ id }) => id),
        ["merge"],
      );
      assert.deepEqual(
        groups.map((group) => group.map(({ id }) => id)),
        [["insert-a", "insert-b"]],
      );
    }
    for (const group of groups) {
      const replayed = sequential.applyDocumentOperations(
        { ...request, operations: group as FolioDocumentOperation[] },
        { undefinedReferences: "refuse" },
      );
      assert.deepEqual(replayed.skipped, []);
    }
    assert.deepEqual(view(sequential), view(batch));
  }
});

test("restate refuses replaceBlock forms whose formatting semantics cannot become a range", () => {
  const preRows = [{ id: "block", text: "Original." }] as Row[];
  const rows = [{ id: "block", text: "Prefix Original." }] as Row[];
  const base = {
    id: "replace",
    type: "replaceBlock",
    blockId: "block",
    text: "Replacement.",
  };
  const textHashOf = () => undefined;

  assert.equal(
    restate({
      operation: { ...base, styleId: "Heading1" },
      preRows,
      rows,
      textHashOf,
    }),
    null,
  );
  assert.equal(
    restate({
      operation: { ...base, preserveFormatting: false },
      preRows,
      rows,
      textHashOf,
    }),
    null,
  );
  assert.equal(
    restate({ operation: base, preRows, rows, textHashOf })?.type,
    "replaceRange",
  );
});

test("the batch comparator defines one total order", () => {
  const addresses: BatchOrderAddress[] = [];
  for (let inputIndex = 0; inputIndex < 4; inputIndex++) {
    for (let position = 0; position < 3; position++) {
      for (const kind of Object.values(BATCH_ANNOTATION_KINDS))
        addresses.push({ type: "annotation", kind, position, inputIndex });
      for (let rank = 0; rank < 3; rank++) {
        addresses.push({ type: "content", position, rank, inputIndex });
      }
      addresses.push({
        type: "cell",
        tablePosition: position,
        bottom: 1,
        right: 2,
        inputIndex,
      });
      addresses.push({
        type: "column",
        tablePosition: position,
        columnIndex: 1,
        insertion: inputIndex % 2 === 0,
        inputIndex,
      });
    }
  }
  const sign = (value: number) => Math.sign(value);
  for (const left of addresses) {
    for (const right of addresses) {
      const comparison = compareBatchOrder(left, right);
      const reverse = sign(compareBatchOrder(right, left));
      assert.ok(
        sign(comparison) === -reverse || (comparison === 0 && reverse === 0),
      );
      if (comparison === 0) assert.deepEqual(left, right);
      for (const last of addresses) {
        if (comparison <= 0 && compareBatchOrder(right, last) <= 0) {
          assert.ok(compareBatchOrder(left, last) <= 0);
        }
      }
    }
  }
});

test("the batch comparator preserves phases within a table and visits nested tables first", () => {
  const sameTable: BatchOrderAddress[] = [
    {
      type: "column",
      tablePosition: 10,
      columnIndex: 0,
      insertion: false,
      inputIndex: 3,
    },
    { type: "cell", tablePosition: 10, bottom: 1, right: 1, inputIndex: 2 },
    { type: "content", position: 10, rank: 1, inputIndex: 1 },
    {
      type: "annotation",
      kind: BATCH_ANNOTATION_KINDS.COMMENT,
      position: 10,
      inputIndex: 0,
    },
  ];
  assert.deepEqual(
    orderBatchOperations(sameTable, (address) => address).map(
      ({ type }) => type,
    ),
    ["annotation", "content", "cell", "column"],
  );

  const outerCell: BatchOrderAddress = {
    type: "cell",
    tablePosition: 10,
    bottom: 2,
    right: 2,
    inputIndex: 0,
  };
  const nestedColumn: BatchOrderAddress = {
    type: "column",
    tablePosition: 20,
    columnIndex: 0,
    insertion: false,
    inputIndex: 1,
  };
  assert.deepEqual(
    orderBatchOperations([outerCell, nestedColumn], (address) => address),
    [nestedColumn, outerCell],
  );
});

test("a table insertion replays before the deletion of its anchor through every three-operation permutation", async () => {
  const outcomes: ReturnType<typeof view>[] = [];
  const split = async () => {
    const fixture = await packDocument(fromMarkdown("Alpha bravo."));
    const reviewer = await openReviewer(fixture);
    const anchor = (reviewer.getContent() as Row[]).at(0);
    assert.ok(anchor);
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [
          { id: "split", type: "splitBlock", blockId: anchor.id, offset: 5 },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    assert.deepEqual(result.skipped, []);
    return reviewer;
  };
  for (const order of ORDERS) {
    const reviewer = await split();
    const sequential = await split();
    const splitAnchor = (reviewer.getContent() as Row[]).at(0);
    assert.ok(splitAnchor);
    const operations = [
      {
        id: "table",
        type: "insertTable" as const,
        blockId: splitAnchor.id,
        rows: [["Term", "Value"]],
      },
      {
        id: "before",
        type: "insertBeforeBlock" as const,
        blockId: splitAnchor.id,
        text: "Before.",
      },
      { id: "delete", type: "deleteBlock" as const, blockId: splitAnchor.id },
    ];
    const replay = sequentialGroups({
      applied: order.flatMap((index) => operations.at(index) ?? []),
      preRows: reviewer.getContent() as Row[],
      mode: "tracked-changes",
    });
    const orderedReplay = replay.flat().map(({ id }) => id);
    assert.ok(orderedReplay.indexOf("table") < orderedReplay.indexOf("delete"));
    for (const group of replay) {
      const replayed = sequential.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: group as FolioDocumentOperation[],
        },
        { undefinedReferences: "refuse" },
      );
      assert.deepEqual(replayed.skipped, []);
    }
    sequential.acceptAll();
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: order.flatMap((index) => operations.at(index) ?? []),
      },
      { undefinedReferences: "refuse" },
    );
    assert.deepEqual(result.skipped, []);
    reviewer.acceptAll();
    assert.deepEqual(view(sequential), view(reviewer));
    outcomes.push(view(reviewer));
  }
  for (const outcome of outcomes.slice(1))
    assert.deepEqual(outcome, outcomes.at(0));
});

test("generated adjacent insertion, merge and replacement mixes equal contract replay", async () => {
  const insertedTexts = [
    "Added clause.",
    "Added 👍🏽 clause.",
    "Cláusula añadida.",
    "סעיף נוסף.",
  ];
  for (const [index, order] of ORDERS.entries()) {
    await compareMix({
      mode: MODES[index % MODES.length] ?? "direct",
      order,
      mirrored: index % 2 === 1,
      inserted: insertedTexts[index % insertedTexts.length] ?? "Added clause.",
    });
  }
});

test("a block addressed and taken out in one batch replays the address first, in either input order", async () => {
  const fixture = await packDocument(
    fromMarkdown("Alpha.\n\nBravo.\n\nCharlie."),
  );
  const rows = (await openReviewer(fixture)).getContent() as Row[];
  const [alpha, bravo] = rows;
  assert.ok(alpha && bravo);
  const cases: [string, FolioDocumentOperation, FolioDocumentOperation][] = [
    [
      "deleted",
      {
        id: "address",
        type: "insertTable",
        blockId: bravo.id,
        rows: [["Term", "Value"]],
      },
      { id: "remove", type: "deleteBlock", blockId: bravo.id },
    ],
    [
      "merged away",
      {
        id: "address",
        type: "insertBeforeBlock",
        blockId: bravo.id,
        text: "Before.",
      },
      {
        id: "remove",
        type: "mergeBlockWithNext",
        blockId: alpha.id,
        separator: " ",
      },
    ],
  ];
  for (const [name, address, remove] of cases) {
    for (const operations of [
      [address, remove],
      [remove, address],
    ]) {
      for (const mode of MODES) {
        const replay = sequentialGroups({
          applied: operations,
          preRows: rows,
          mode,
        });
        const order = replay.flat().map(({ id }) => id);
        assert.ok(
          order.indexOf("address") < order.indexOf("remove"),
          `${name}, ${mode}: ${order.join(", ")}`,
        );
        const sequential = await openReviewer(fixture);
        for (const group of replay) {
          const replayed = sequential.applyDocumentOperations(
            {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              mode,
              operations: group as FolioDocumentOperation[],
            },
            { undefinedReferences: "refuse" },
          );
          assert.deepEqual(replayed.skipped, [], `${name}, ${mode}`);
        }
      }
    }
  }
});

/** Apply `operations` as one batch and in the replay's order, to independent copies. */
const compareWithReplay = async (
  fixture: Uint8Array,
  mode: "direct" | "tracked-changes" | "suggested",
  operations: readonly FolioDocumentOperation[],
) => {
  const batched = await openReviewer(fixture);
  const preRows = batched.getContent() as Row[];
  const joinSources = new Set(
    batched
      .getChanges()
      .flatMap(({ type, blockId }) =>
        type === "paragraphMarkDeleted" && blockId !== null ? [blockId] : [],
      ),
  );
  const batch = batched.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [...operations],
    },
    { undefinedReferences: "refuse" },
  );
  assert.deepEqual(batch.skipped, [], `${mode}: batch`);
  const sequential = await openReviewer(fixture);
  for (const group of sequentialGroups({
    applied: operations,
    preRows,
    mode,
    joinsInto: pendingJoinTargets({
      rows: preRows,
      markDeleted: joinSources,
      wordsDeleted: wordsDeletedIds(batched),
    }),
    goWhole: blanksGoingWhole(preRows, joinSources),
  })) {
    const replayed = sequential.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: group as FolioDocumentOperation[],
      },
      { undefinedReferences: "refuse" },
    );
    assert.deepEqual(replayed.skipped, [], `${mode}: one at a time`);
  }
  assert.deepEqual(view(sequential), view(batched), mode);
};

for (const namedFrom of ["left", "right"] as const) {
  test(`a table divider is deleted after both tables land from the ${namedFrom} anchors`, async () => {
    const fixture = await packDocument(
      fromMarkdown("Alpha.\n\nDivider.\n\nOmega."),
    );
    const reviewer = await openReviewer(fixture);
    const rows = reviewer.getContent() as Row[];
    const [left, divider, right] = rows;
    assert.ok(left && divider && right);
    const tables: FolioDocumentOperation[] = [
      {
        id: "left-table",
        type: "insertTable",
        blockId: namedFrom === "left" ? left.id : divider.id,
        position: namedFrom === "left" ? "after" : "before",
        rows: [["Left table."]],
      },
      {
        id: "right-table",
        type: "insertTable",
        blockId: namedFrom === "left" ? divider.id : right.id,
        position: namedFrom === "left" ? "after" : "before",
        rows: [["Right table."]],
      },
    ];
    const applied: FolioDocumentOperation[] = [
      ...tables,
      { id: "empty-divider", type: "deleteBlock", blockId: divider.id },
    ];
    const groups = sequentialGroups({
      applied,
      preRows: rows,
      mode: "tracked-changes",
    });
    assert.equal(groups.flat().at(-1)?.id, "empty-divider");
    for (const operations of groups) {
      const result = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: operations as FolioDocumentOperation[],
        },
        { undefinedReferences: "refuse" },
      );
      assert.deepEqual(result.skipped, []);
    }
    reviewer.acceptAll();
    assert.deepEqual(
      reviewer.getContent().map(({ text }) => text),
      ["Alpha.", "Left table.", "", "Right table.", "Omega."],
    );
  });
}

for (const deleteAllRows of [false, true]) {
  test(
    deleteAllRows
      ? "deleting every row removes the table divider dependency"
      : "deleting one row leaves a standing table for the divider replay",
    async () => {
      const fixture = await packDocument(
        fromMarkdown(
          "Alpha.\n\nDivider.\n\n| Header |\n| --- |\n| Body |\n\nOmega.",
        ),
      );
      const batch = await openReviewer(fixture);
      const preRows = batch.getContent() as Row[];
      const [alpha, divider, header, body] = preRows;
      assert.ok(alpha && divider && header && body);
      const applied: FolioDocumentOperation[] = [
        {
          id: "insert",
          type: "insertTable",
          blockId: alpha.id,
          rows: [["Inserted"]],
        },
        { id: "empty-divider", type: "deleteBlock", blockId: divider.id },
        ...[header, ...(deleteAllRows ? [body] : [])].map(
          ({ id: blockId }) => ({
            id: `remove-${blockId}`,
            type: "deleteTableRow" as const,
            blockId,
          }),
        ),
      ];
      const mode = "tracked-changes";
      const groups = sequentialGroups({ applied, preRows, mode });
      const ordered = groups.flat().map(({ id }) => id);
      assert.equal(
        ordered.indexOf("insert") < ordered.indexOf("empty-divider"),
        !deleteAllRows,
      );
      if (deleteAllRows) return;
      const apply = (
        reviewer: Awaited<ReturnType<typeof openReviewer>>,
        operations: FolioDocumentOperation[],
      ) => {
        const result = reviewer.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode,
            operations,
          },
          { undefinedReferences: "refuse" },
        );
        assert.deepEqual(result.skipped, []);
      };
      apply(batch, applied);
      batch.acceptAll();
      const sequential = await openReviewer(fixture);
      for (const operations of groups)
        apply(sequential, operations as FolioDocumentOperation[]);
      sequential.acceptAll();
      const paragraphText = ({ text }: { text: string }) => text;
      const accepted = ["Alpha.", "Inserted", "", "Body", "Omega."];
      assert.deepEqual(batch.getContent().map(paragraphText), accepted);
      assert.deepEqual(sequential.getContent().map(paragraphText), accepted);
    },
  );
}

test("a row deletion replays after an insertion anchored in that row", async () => {
  const fixture = await packDocument(
    fromMarkdown("Alpha.\n\n| Term | Value |\n| --- | --- |\n| A | B |"),
  );
  const rows = (await openReviewer(fixture)).getContent() as Row[];
  const cell = rows.find(({ table }) => table !== undefined);
  assert.ok(cell);
  const remove: FolioDocumentOperation = {
    id: "remove",
    type: "deleteTableRow",
    blockId: cell.id,
  };
  const insert: FolioDocumentOperation = {
    id: "insert",
    type: "insertBeforeBlock",
    blockId: cell.id,
    text: "Before.",
    tablePlacement: "besideTable",
  };
  for (const mode of [...MODES, "suggested"] as const) {
    await compareWithReplay(fixture, mode, [remove, insert]);
    await compareWithReplay(fixture, mode, [insert, remove]);
  }
});

test("a sole paragraph's deletion replays first, as the batch runs it", async () => {
  const fixture = await packDocument(fromMarkdown("Only."));
  const rows = (await openReviewer(fixture)).getContent() as Row[];
  const only = rows.at(0);
  assert.ok(only);
  const remove: FolioDocumentOperation = {
    id: "remove",
    type: "deleteBlock",
    blockId: only.id,
  };
  const insert: FolioDocumentOperation = {
    id: "insert",
    type: "insertBeforeBlock",
    blockId: only.id,
    text: "Before.",
  };
  for (const mode of MODES) {
    await compareWithReplay(fixture, mode, [remove, insert]);
    await compareWithReplay(fixture, mode, [insert, remove]);
  }
});

test("a block after a pending join replays ahead of a split of the paragraph it joins", async () => {
  const source = await openReviewer(
    await packDocument(
      fromMarkdown("Alpha.\n\nClause.\n\nSigned in two copies.\n\nEnd."),
    ),
  );
  const [, clause, survivor] = source.getContent();
  assert.ok(clause && survivor);
  source.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        {
          id: "merge",
          type: "mergeBlockWithNext",
          blockId: clause.id,
          separator: " ",
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  const fixture = new Uint8Array(await source.toBuffer());
  const reopened = await openReviewer(fixture);
  const rows = reopened.getContent() as Row[];
  assert.deepEqual(
    pendingJoinTargets({
      rows,
      markDeleted: new Set([clause.id]),
      wordsDeleted: wordsDeletedIds(reopened),
    }),
    new Map([
      [
        clause.id,
        {
          survivor: survivor.id,
          keepsWords: true,
          holdsStruckWords: false,
          source: PENDING_JOIN_SOURCES.JOINS_IN,
        },
      ],
    ]),
  );
  const insert: FolioDocumentOperation = {
    id: "insert",
    type: "insertTable",
    blockId: clause.id,
    rows: [["Term", "Value"]],
  };
  const split: FolioDocumentOperation = {
    id: "split",
    type: "splitBlock",
    blockId: survivor.id,
    offset: 14,
  };
  for (const mode of MODES) {
    await compareWithReplay(fixture, mode, [insert, split]);
    await compareWithReplay(fixture, mode, [split, insert]);
  }
});

test("a block after a paragraph joining an emptied final one replays ahead of its new words", async () => {
  const source = await openReviewer(
    await packDocument(fromMarkdown("Alpha.\n\nThe Buyer pays.\n\nSigned.")),
  );
  const [, buyer, final] = source.getContent();
  assert.ok(buyer && final);
  // Deleting the final paragraph tracked deletes its words and the break
  // before it: the paragraph before it joins it, which has no words left.
  source.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "delete", type: "deleteBlock", blockId: final.id }],
    },
    { undefinedReferences: "refuse" },
  );
  const fixture = new Uint8Array(await source.toBuffer());
  const reopened = await openReviewer(fixture);
  const rows = reopened.getContent() as Row[];
  const sources = new Set(
    reopened
      .getChanges()
      .flatMap(({ type, blockId }) =>
        type === "paragraphMarkDeleted" && blockId !== null ? [blockId] : [],
      ),
  );
  assert.deepEqual(
    pendingJoinTargets({
      rows,
      markDeleted: sources,
      wordsDeleted: wordsDeletedIds(reopened),
    }),
    new Map([
      [
        buyer.id,
        {
          survivor: final.id,
          keepsWords: false,
          holdsStruckWords: true,
          source: PENDING_JOIN_SOURCES.JOINS_IN,
        },
      ],
    ]),
  );
  const insert: FolioDocumentOperation = {
    id: "insert",
    type: "insertAfterBlock",
    blockId: buyer.id,
    text: "Inserted.",
  };
  const replace: FolioDocumentOperation = {
    id: "replace",
    type: "replaceBlock",
    blockId: final.id,
    text: "Replaced.",
  };
  // Put before the emptied paragraph, a block lands in the same gap.
  const before: FolioDocumentOperation = {
    id: "before",
    type: "insertBeforeBlock",
    blockId: final.id,
    text: "Before.",
  };
  for (const mode of ["tracked-changes", "suggested"] as const) {
    await compareWithReplay(fixture, mode, [insert, replace]);
    await compareWithReplay(fixture, mode, [replace, insert]);
    await compareWithReplay(fixture, mode, [before, replace]);
    await compareWithReplay(fixture, mode, [replace, before]);
    await compareWithReplay(fixture, mode, [insert, before, replace]);
  }
});

const TABLE_BETWEEN =
  "Alpha.\n\n| Term | Value |\n| --- | --- |\n| A | B |\n\nOmega.";

test("blocks put beside a table from a cell replay in one gap, as the batch names them", async () => {
  const fixture = await packDocument(fromMarkdown(TABLE_BETWEEN));
  const rows = (await openReviewer(fixture)).getContent() as Row[];
  const cell = rows.find(({ table }) => table !== undefined);
  assert.ok(cell);
  const table: FolioDocumentOperation = {
    id: "table",
    type: "insertTable",
    blockId: cell.id,
    rows: [["Added", "Table"]],
  };
  const after: FolioDocumentOperation = {
    id: "after",
    type: "insertAfterBlock",
    blockId: cell.id,
    text: "After.",
    tablePlacement: "besideTable",
  };
  for (const operations of [
    [table, after],
    [after, table],
  ]) {
    assert.deepEqual(
      sequentialGroups({ applied: operations, preRows: rows, mode: "direct" }),
      [operations],
    );
    for (const mode of MODES)
      await compareWithReplay(fixture, mode, operations);
  }
});

test("blocks beside a table accepting removes replay in one gap, as the batch names them", async () => {
  const source = await openReviewer(
    await packDocument(fromMarkdown(TABLE_BETWEEN)),
  );
  const alpha = source.getContent().at(0);
  const cell = source.getContent().find(({ table }) => table !== undefined);
  assert.ok(alpha && cell);
  const removed = source.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "delete", type: "deleteTable", blockId: cell.id }],
    },
    { undefinedReferences: "refuse" },
  );
  assert.deepEqual(removed.skipped, []);
  const liveRows = source.getContent() as Row[];
  source.acceptAll();
  // Accepted, the rows the batch is read against have no table.
  const preRows = source.getContent() as Row[];
  assert.ok(preRows.every(({ table }) => table === undefined));
  const before: FolioDocumentOperation = {
    id: "before",
    type: "insertBeforeBlock",
    blockId: cell.id,
    text: "Before.",
  };
  const table: FolioDocumentOperation = {
    id: "table",
    type: "insertTable",
    blockId: alpha.id,
    rows: [["Added", "Table"]],
  };
  for (const operations of [
    [before, table],
    [table, before],
  ])
    assert.deepEqual(
      sequentialGroups({
        applied: operations,
        preRows,
        liveRows,
        mode: "tracked-changes",
      }),
      [operations],
    );
});

test("a block after a paragraph with no words joining one that keeps them replays right after it", async () => {
  const source = await openReviewer(
    await packDocument(fromMarkdown("Alpha.\n\nGone.\n\nSigned.")),
  );
  const [, gone, signed] = source.getContent();
  assert.ok(gone && signed);
  // Deleting a paragraph tracked deletes its words and its break: it joins
  // the next paragraph with no words of its own.
  source.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "delete", type: "deleteBlock", blockId: gone.id }],
    },
    { undefinedReferences: "refuse" },
  );
  const fixture = new Uint8Array(await source.toBuffer());
  const reopened = await openReviewer(fixture);
  const rows = reopened.getContent() as Row[];
  const sources = new Set(
    reopened
      .getChanges()
      .flatMap(({ type, blockId }) =>
        type === "paragraphMarkDeleted" && blockId !== null ? [blockId] : [],
      ),
  );
  assert.deepEqual(
    pendingJoinTargets({
      rows,
      markDeleted: sources,
      wordsDeleted: wordsDeletedIds(reopened),
    }),
    new Map([
      [
        gone.id,
        {
          survivor: signed.id,
          keepsWords: true,
          holdsStruckWords: false,
          source: PENDING_JOIN_SOURCES.GOES_WHOLE,
        },
      ],
    ]),
  );
  const table: FolioDocumentOperation = {
    id: "table",
    type: "insertTable",
    blockId: gone.id,
    rows: [["Term", "Value"]],
  };
  const after: FolioDocumentOperation = {
    id: "after",
    type: "insertAfterBlock",
    blockId: gone.id,
    text: "After.",
  };
  const before: FolioDocumentOperation = {
    id: "before",
    type: "insertBeforeBlock",
    blockId: signed.id,
    text: "Before.",
  };
  const restyle: FolioDocumentOperation = {
    id: "restyle",
    type: "setBlockParagraphProperties",
    blockId: signed.id,
    properties: { styleId: "Heading2" },
  };
  for (const placed of [table, after]) {
    await compareWithReplay(fixture, "tracked-changes", [placed, before]);
    await compareWithReplay(fixture, "tracked-changes", [before, placed]);
    await compareWithReplay(fixture, "tracked-changes", [
      restyle,
      before,
      placed,
    ]);
  }
});

test("blocks put on both sides of a paragraph accepting removes whole replay in one gap, as the batch names them", async () => {
  const source = await openReviewer(
    await packDocument(fromMarkdown("Alpha.\n\nGone.\n\nSigned.")),
  );
  const [alpha, gone, signed] = source.getContent();
  assert.ok(alpha && gone && signed);
  source.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "delete", type: "deleteBlock", blockId: gone.id }],
    },
    { undefinedReferences: "refuse" },
  );
  const fixture = new Uint8Array(await source.toBuffer());
  const reopened = await openReviewer(fixture);
  const rows = reopened.getContent() as Row[];
  const goWhole = blanksGoingWhole(rows, markDeletedIds(reopened));
  assert.deepEqual(goWhole, new Set([gone.id]));
  const after: FolioDocumentOperation = {
    id: "after",
    type: "insertAfterBlock",
    blockId: alpha.id,
    text: "After.",
  };
  const before: FolioDocumentOperation = {
    id: "before",
    type: "insertBeforeBlock",
    blockId: signed.id,
    text: "Before.",
  };
  for (const operations of [
    [after, before],
    [before, after],
  ]) {
    for (const mode of MODES) {
      assert.deepEqual(
        sequentialGroups({ applied: operations, preRows: rows, mode, goWhole }),
        [operations],
      );
      await compareWithReplay(fixture, mode, operations);
    }
  }
});

/** A batch and its operations one at a time, in input order, on copies. */
const compareWithInputOrder = async (
  fixture: Uint8Array,
  operations: readonly FolioDocumentOperation[],
) => {
  const batched = await openReviewer(fixture);
  const sequential = await openReviewer(fixture);
  const apply = (
    reviewer: Awaited<ReturnType<typeof openReviewer>>,
    batch: readonly FolioDocumentOperation[],
  ) =>
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [...batch],
      },
      { undefinedReferences: "refuse" },
    );
  assert.deepEqual(apply(batched, operations).skipped, [], "batch");
  for (const operation of operations)
    assert.deepEqual(apply(sequential, [operation]).skipped, [], operation.id);
  assert.deepEqual(view(sequential), view(batched), "input order");
};

type PendingJoinFixtureOptions = {
  markdown: string;
  /** What becomes of the middle paragraph's words; its break stays pending. */
  words: "accepted" | "rejected";
};

/** `markdown` with its middle paragraph's deletion tracked, words decided. */
const pendingJoinFixture = async ({
  markdown,
  words,
}: PendingJoinFixtureOptions) => {
  const source = await openReviewer(await packDocument(fromMarkdown(markdown)));
  const [, joining, survivor] = source.getContent();
  assert.ok(joining && survivor);
  source.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "delete", type: "deleteBlock", blockId: joining.id }],
    },
    { undefinedReferences: "refuse" },
  );
  const deletion = source
    .getChanges()
    .find(({ type, blockId }) => type === "deletion" && blockId === joining.id);
  assert.ok(deletion);
  assert.ok(
    words === "accepted"
      ? source.acceptChange(deletion)
      : source.rejectChange(deletion),
  );
  const fixture = new Uint8Array(await source.toBuffer());
  const reopened = await openReviewer(fixture);
  assert.deepEqual(
    pendingJoinTargets({
      rows: reopened.getContent() as Row[],
      markDeleted: markDeletedIds(reopened),
      wordsDeleted: wordsDeletedIds(reopened),
    }),
    new Map([
      [
        joining.id,
        {
          survivor: survivor.id,
          keepsWords: true,
          holdsStruckWords: false,
          source: PENDING_JOIN_SOURCES.JOINS_IN,
        },
      ],
    ]),
  );
  return { fixture, joining, survivor };
};

/** `operations` in every order. */
const everyOrder = (
  operations: readonly FolioDocumentOperation[],
): FolioDocumentOperation[][] =>
  ORDERS.map((order) => {
    const ordered = order.flatMap((index) => operations.at(index) ?? []);
    assert.equal(ordered.length, operations.length);
    return ordered;
  });

test("blocks put before the paragraphs of a pending join replay in one gap, as the batch names them", async () => {
  const { fixture, joining, survivor } = await pendingJoinFixture({
    markdown: "Alpha.\n\nJoined words.\n\nSigned.",
    words: "rejected",
  });
  for (const ordered of everyOrder([
    {
      id: "beforeJoining",
      type: "insertBeforeBlock",
      blockId: joining.id,
      text: "First.",
    },
    {
      id: "beforeSurvivor",
      type: "insertBeforeBlock",
      blockId: survivor.id,
      text: "Second.",
    },
    {
      id: "afterSurvivor",
      type: "insertAfterBlock",
      blockId: survivor.id,
      text: "Third.",
    },
  ])) {
    await compareWithReplay(fixture, "tracked-changes", ordered);
    // The paragraphs of the join are one gap, so the batch also leaves what
    // its operations leave one at a time in the order it names them.
    await compareWithInputOrder(fixture, ordered);
  }
});

test("a block after an empty paragraph joining the next replays ahead of a split of that one", async () => {
  const { fixture, joining, survivor } = await pendingJoinFixture({
    markdown: "Alpha.\n\nPayment.\n\nSigned in two copies.",
    words: "accepted",
  });
  for (const ordered of everyOrder([
    {
      id: "table",
      type: "insertTable",
      blockId: joining.id,
      rows: [["Term", "Value"]],
    },
    { id: "split", type: "splitBlock", blockId: survivor.id, offset: 14 },
    {
      id: "after",
      type: "insertAfterBlock",
      blockId: joining.id,
      text: "After.",
    },
  ]))
    await compareWithReplay(fixture, "tracked-changes", ordered);
});

for (const receiverWords of ["kept", "deleted"] as const)
  test(`a property edit of the paragraph a wordless one joins keeps its batch order beside a new block: ${receiverWords} words`, async () => {
    const source = await openReviewer(
      await packDocument(
        fromMarkdown("Alpha.\n\nJoined words.\n\n## Last words.\n\nOmega."),
      ),
    );
    const [, joining, receiver] = source.getContent();
    assert.ok(joining && receiver);
    const pending: FolioDocumentOperation[] = [
      { id: "empty", type: "replaceBlock", blockId: joining.id, text: "" },
      { id: "join", type: "mergeBlockWithNext", blockId: joining.id },
      ...(receiverWords === "deleted"
        ? [
            {
              id: "words",
              type: "replaceBlock",
              blockId: receiver.id,
              text: "",
            } as const,
          ]
        : []),
    ];
    for (const operation of pending)
      assert.deepEqual(
        source.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode: "tracked-changes",
            operations: [operation],
          },
          { undefinedReferences: "refuse" },
        ).skipped,
        [],
      );
    const fixture = new Uint8Array(await source.toBuffer());
    const restyle: FolioDocumentOperation = {
      id: "restyle",
      type: "setBlockParagraphProperties",
      blockId: receiver.id,
      properties: { styleId: "Heading1" },
    };
    for (const type of ["insertBeforeBlock", "insertAfterBlock"] as const)
      for (const { id: blockId } of [joining, receiver]) {
        const insert: FolioDocumentOperation = {
          id: "insert",
          type,
          blockId,
          text: "Inserted.",
        };
        for (const mode of ["tracked-changes", "direct"] as const)
          for (const ordered of [
            [insert, restyle],
            [restyle, insert],
          ])
            await compareWithReplay(fixture, mode, ordered);
      }
    for (const beside of [joining, receiver])
      for (const mode of ["tracked-changes", "direct"] as const)
        for (const ordered of everyOrder([
          {
            id: "before",
            type: "insertBeforeBlock",
            blockId: receiver.id,
            text: "Before.",
          },
          restyle,
          {
            id: "after",
            type: "insertAfterBlock",
            blockId: beside.id,
            text: "After.",
          },
        ]))
          await compareWithReplay(fixture, mode, ordered);
    // A replacement of the receiver's words listed first still runs last.
    await compareWithReplay(fixture, "direct", [
      {
        id: "replace",
        type: "replaceBlock",
        blockId: receiver.id,
        text: "Fresh.",
      },
      {
        id: "before",
        type: "insertBeforeBlock",
        blockId: receiver.id,
        text: "Before.",
      },
      restyle,
    ]);
  });

/** The edits of a pending join's last paragraph, each naming it. */
const JOIN_END_EDITS = {
  delete: { type: "deleteBlock" },
  merge: { type: "mergeBlockWithNext" },
  replace: { type: "replaceBlock", text: "Replaced." },
  empty: { type: "replaceBlock", text: "" },
  "empty by words": {
    type: "replaceInBlock",
    find: "Last words.",
    replace: "",
  },
  restyle: {
    type: "setBlockParagraphProperties",
    properties: { alignment: "center" },
  },
} as const;

/** Why a batch may refuse one of the two operations: nothing to replay then. */
const JOIN_END_REFUSALS = new Set([
  "overlappingOperation",
  "pendingParagraphMarkDeletion",
  "noopOperation",
  "missingFind",
  "pendingParagraphPropertyChange",
]);

for (const mode of ["tracked-changes", "suggested", "direct"] as const)
  for (const joinEndWords of ["kept", "deleted"] as const)
    for (const [edit, change] of Object.entries(JOIN_END_EDITS))
      test(`a block beside a pending join replays before the join's last paragraph changes: ${mode}, ${joinEndWords} words, ${edit}`, async () => {
        const source = await openReviewer(
          await packDocument(
            fromMarkdown("Alpha.\n\n## Joined words.\n\nLast words.\n\nOmega."),
          ),
        );
        const [, joining, survivor] = source.getContent();
        assert.ok(joining && survivor);
        const pending: FolioDocumentOperation[] = [
          { id: "join", type: "mergeBlockWithNext", blockId: joining.id },
          ...(joinEndWords === "deleted"
            ? [
                {
                  id: "words",
                  type: "replaceBlock",
                  blockId: survivor.id,
                  text: "",
                } as const,
              ]
            : []),
        ];
        for (const operation of pending)
          assert.deepEqual(
            source.applyDocumentOperations(
              {
                version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                mode: "tracked-changes",
                operations: [operation],
              },
              { undefinedReferences: "refuse" },
            ).skipped,
            [],
          );
        const fixture = new Uint8Array(await source.toBuffer());
        let compared = 0;
        for (const position of ["before", "after"] as const)
          for (const { id: blockId } of [joining, survivor]) {
            const inserts: FolioDocumentOperation[] = [
              {
                id: "insert",
                type:
                  position === "before"
                    ? "insertBeforeBlock"
                    : "insertAfterBlock",
                blockId,
                text: "Inserted.",
              },
              // A suggestion takes no table.
              ...(mode === "suggested"
                ? []
                : [
                    {
                      id: "table",
                      type: "insertTable",
                      blockId,
                      position,
                      rows: [["Inserted."]],
                    } as const,
                  ]),
            ];
            const operation: FolioDocumentOperation = {
              id: "edit",
              blockId: survivor.id,
              ...change,
            };
            for (const insert of inserts)
              for (const ordered of [
                [insert, operation],
                [operation, insert],
              ]) {
                const probe = await openReviewer(fixture);
                const { skipped } = probe.applyDocumentOperations(
                  {
                    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                    mode,
                    operations: ordered,
                  },
                  { undefinedReferences: "refuse" },
                );
                if (skipped.length > 0) {
                  for (const { reason } of skipped)
                    assert.ok(JOIN_END_REFUSALS.has(reason), reason);
                  continue;
                }
                await compareWithReplay(fixture, mode, ordered);
                compared += 1;
              }
          }
        // A paragraph with no words left has none to take, and one in a pending
        // join takes no tracked property edit: every such batch refuses an operation.
        const refused =
          (edit === "restyle" && mode !== "direct") ||
          (joinEndWords === "deleted" && edit.startsWith("empty"));
        assert.equal(compared > 0, !refused);
      });

test("an insertion can retarget the pending join a later insertion reads", async () => {
  const { fixture, joining, survivor } = await pendingJoinFixture({
    markdown: "Alpha.\n\nJoined words.\n\nSigned.",
    words: "rejected",
  });
  const first = (await openReviewer(fixture)).getContent().at(0);
  assert.ok(first);
  for (const operations of everyOrder([
    {
      id: "replace",
      type: "replaceBlock",
      blockId: first.id,
      text: "Revised alpha.",
    },
    {
      id: "before",
      type: "insertBeforeBlock",
      blockId: survivor.id,
      text: "Before the joint clause.",
    },
    {
      id: "after",
      type: "insertAfterBlock",
      blockId: joining.id,
      text: "The new receiver.",
    },
  ]))
    await compareWithReplay(fixture, "tracked-changes", operations);
});

const ALL_MODES = ["direct", "tracked-changes", "suggested"] as const;

const formattingProjection = (rows: readonly Row[]) =>
  rows.map(
    ({ text, kind, styleId, headingLevel, listLevel, listReference }) => ({
      text,
      kind,
      styleId,
      headingLevel,
      listLevel,
      listReference,
    }),
  );

test("opposite-side gap insertions with a property write on the following block match replay in every order (#4479)", async () => {
  const fixture = await packDocument(
    fromMarkdown("Scope.\n\nDefinitions.\n\nClosing."),
  );
  const preRows = (await openReviewer(fixture)).getContent() as Row[];
  const [scope, definitions] = preRows;
  assert.ok(scope && definitions);
  const operations: FolioDocumentOperation[] = [
    {
      id: "before",
      type: "insertBeforeBlock",
      blockId: definitions.id,
      text: "Invoice.",
    },
    {
      id: "props",
      type: "setBlockParagraphProperties",
      blockId: definitions.id,
      properties: { numbering: { kind: "newList", format: "bullet" } },
    },
    {
      id: "after",
      type: "insertAfterBlock",
      blockId: scope.id,
      text: "Period.",
    },
  ];
  for (const mode of ALL_MODES) {
    for (const ordered of everyOrder(operations)) {
      const batched = await openReviewer(fixture);
      const batchResult = batched.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: ordered,
        },
        { undefinedReferences: "refuse" },
      );
      assert.deepEqual(batchResult.skipped, [], `${mode}: batch`);
      const replayed = await openReviewer(fixture);
      for (const group of sequentialGroups({
        applied: ordered,
        preRows,
        mode,
      })) {
        const step = replayed.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode,
            operations: group as FolioDocumentOperation[],
          },
          { undefinedReferences: "refuse" },
        );
        assert.deepEqual(step.skipped, [], `${mode}: replay`);
      }
      assert.deepEqual(
        formattingProjection(batched.getContent() as Row[]),
        formattingProjection(replayed.getContent() as Row[]),
        `${mode}: ${ordered.map(({ id }) => id).join(",")}`,
      );
    }
  }
});

test("direct final deletion with a property edit and insertion on its kept carrier matches replay in every order (#4468)", async () => {
  const fixture = await packDocument(fromMarkdown("Carrier.\n\nFinal."));
  const preRows = (await openReviewer(fixture)).getContent() as Row[];
  const [carrier, finalBlock] = preRows;
  assert.ok(carrier && finalBlock);
  const operations: FolioDocumentOperation[] = [
    {
      id: "props",
      type: "setBlockParagraphProperties",
      blockId: carrier.id,
      properties: { styleId: "Heading2" },
    },
    {
      id: "before",
      type: "insertBeforeBlock",
      blockId: carrier.id,
      text: "Term.",
    },
    {
      id: "delete",
      type: "deleteBlock",
      blockId: finalBlock.id,
    },
  ];
  for (const ordered of everyOrder(operations)) {
    const groups = sequentialGroups({
      applied: ordered,
      preRows,
      mode: "direct",
    });
    const flat = groups.flat();
    const propsAt = flat.findIndex(({ id }) => id === "props");
    const deleteAt = flat.findIndex(({ id }) => id === "delete");
    assert.ok(
      propsAt < deleteAt,
      `props must precede direct final deletion (${ordered.map(({ id }) => id).join(",")})`,
    );
    const batched = await openReviewer(fixture);
    const batchResult = batched.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: ordered,
      },
      { undefinedReferences: "refuse" },
    );
    assert.deepEqual(batchResult.skipped, [], "direct: batch");
    const replayed = await openReviewer(fixture);
    const identities = createParagraphIdentityRemapping();
    for (const group of groups) {
      const liveIds = new Set(replayed.getContent().map(({ id }) => id));
      const remapped: FolioDocumentOperation[] = [];
      for (const operation of group) {
        const next =
          typeof operation.blockId === "string"
            ? {
                ...operation,
                blockId: identities.resolve(operation.blockId, liveIds),
              }
            : operation;
        remapped.push(next as FolioDocumentOperation);
      }
      const step = replayed.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "direct",
          operations: remapped,
        },
        { undefinedReferences: "refuse" },
      );
      assert.deepEqual(step.skipped, [], "direct: replay");
      identities.record({ applied: step.applied, mode: "direct" });
    }
    assert.deepEqual(
      formattingProjection(batched.getContent() as Row[]),
      formattingProjection(replayed.getContent() as Row[]),
      `direct: ${ordered.map(({ id }) => id).join(",")}`,
    );
  }
});

/**
 * Paragraphs a reviewer left as `states` says, a letter each: `K` kept; `B`
 * blank, its mark kept; `D` deleted, its words and mark pending; `E` emptied,
 * its mark pending; `J` its words kept, its mark pending.
 */
const paragraphsLeftAs = async (states: string) => {
  const source = await openReviewer(
    await packDocument(
      fromMarkdown(
        [...states]
          .map((_, index) => `${index % 2 === 0 ? "## " : ""}Words ${index}.`)
          .join("\n\n"),
      ),
    ),
  );
  const ids = source.getContent().map(({ id }) => id);
  for (const [index, state] of [...states].entries()) {
    const blockId = ids.at(index);
    assert.ok(blockId);
    if (state === "K") continue;
    const { skipped } = source.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: state === "B" ? "direct" : "tracked-changes",
        operations: [
          state === "B"
            ? { id: "blank", type: "replaceBlock", blockId, text: "" }
            : { id: "delete", type: "deleteBlock", blockId },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    assert.deepEqual(skipped, []);
    if (state === "B" || state === "D") continue;
    const deletion = source
      .getChanges()
      .find(
        (change) => change.type === "deletion" && change.blockId === blockId,
      );
    assert.ok(deletion);
    assert.ok(
      state === "E"
        ? source.acceptChange(deletion)
        : source.rejectChange(deletion),
    );
  }
  return { fixture: new Uint8Array(await source.toBuffer()), ids };
};

/** Pairs a batch does not apply as one at a time, each an expected failure. */
const KNOWN_FAILING_PAIRS: readonly {
  states: string;
  pair: readonly [string, string];
  finding: Finding;
}[] = [
  {
    states: "EJK",
    pair: ["insertAfterBlock-1", "insertAfterBlock-0"],
    finding: "BATCH_PLACES_BEFORE_THE_JOINS_NEW_END",
  },
  {
    states: "JDK",
    pair: ["insertAfterBlock-0", "insertBeforeBlock-1"],
    finding: "BATCH_STYLES_BY_THE_JOIN_IT_READ",
  },
];

const viewAfter = async (
  fixture: Uint8Array,
  batches: readonly (readonly FolioDocumentOperation[])[],
) => {
  const reviewer = await openReviewer(fixture);
  for (const operations of batches) {
    const { skipped } = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [...operations],
      },
      { undefinedReferences: "refuse" },
    );
    assert.deepEqual(skipped, []);
  }
  const read = () =>
    reviewer.getContent().map(({ id, text, styleId, headingLevel }) => ({
      id,
      text,
      styleId,
      headingLevel,
    }));
  const live = read();
  reviewer.acceptAll();
  return { live, accepted: read() };
};

type Read = Awaited<ReturnType<typeof viewAfter>>;
type Block = Read["live"][number];
type Insertion = FolioDocumentOperation & {
  type: "insertBeforeBlock" | "insertAfterBlock";
  text: string;
};

const LABEL = /Words \d\.|insert(?:Before|After)Block \d\./gu;

/** What a paragraph with no words reads as among the labels. */
const BLANK = "¶";

/** Each block's labels: the words it holds, or `BLANK`. */
const blockLabels = ({ text }: Block): string[] =>
  text === "" ? [BLANK] : (text.match(LABEL) ?? []);

const labelsOf = (blocks: readonly Block[]): string[] =>
  blocks.flatMap(blockLabels);

type GapOptions = {
  blocks: readonly Block[];
  insertion: Insertion;
  original: ReadonlySet<string>;
  goesWhole: ReadonlySet<string>;
};

/**
 * The gap an insertion lands in, read from the live blocks right after it
 * ran: how many of the document's own blocks stand before it; put before a
 * block, before the blocks right before it that accepting removes whole.
 */
const gapOf = ({ blocks, insertion, original, goesWhole }: GapOptions) => {
  let end = blocks.findIndex(({ text }) => text === insertion.text);
  assert.ok(end >= 0, `${insertion.text} is missing`);
  if (insertion.type === "insertBeforeBlock")
    while (end > 0 && goesWhole.has(blocks[end - 1]?.id ?? "")) end -= 1;
  return blocks.slice(0, end).filter(({ id }) => original.has(id)).length;
};

/** An inserted block's properties as `blocks` read them. */
const propertiesOf = (blocks: readonly Block[], { text }: Insertion) => {
  const block = blocks.find((each) => each.text === text);
  assert.ok(block, `${text} is missing`);
  return { styleId: block.styleId, headingLevel: block.headingLevel };
};

/**
 * A pair as one batch reads as the two applied one at a time in batch order:
 * each block lands in the gap it lands in one at a time, blocks in one gap
 * keep the batch's order there, and accepted the document reads in that
 * order, the contract `batchInsertionGaps.property.test.ts` in core states.
 * Each block takes the properties it takes one at a time. This asks nothing
 * of `sequentialGroups`, which replays a group as a batch, so it also judges
 * the pairs that share one.
 */
const compareWithOneAtATime = async (
  fixture: Uint8Array,
  first: Insertion,
  second: Insertion,
) => {
  const before = await viewAfter(fixture, []);
  const original = new Set(before.live.map(({ id }) => id));
  const kept = new Set(before.accepted.map(({ id }) => id));
  const goesWhole = new Set(
    before.live.flatMap(({ id, text }) =>
      text === "" && !kept.has(id) ? [id] : [],
    ),
  );
  const surviving = new Set(
    before.accepted.flatMap(({ text }) => text.match(LABEL) ?? []),
  );
  const afterFirst = await viewAfter(fixture, [[first]]);
  const inOrder = await viewAfter(fixture, [[first], [second]]);
  const gaps = [
    gapOf({ blocks: afterFirst.live, insertion: first, original, goesWhole }),
    gapOf({ blocks: inOrder.live, insertion: second, original, goesWhole }),
  ];
  // A paragraph with no words stays blank where it does one at a time: a
  // join keeps the identity of the paragraph it runs into.
  const blank = new Set(
    inOrder.accepted.flatMap(({ id, text }) => (text === "" ? [id] : [])),
  );
  const expected: string[] = [];
  for (const [index, block] of [...before.live, undefined].entries()) {
    for (const [at, insertion] of [first, second].entries())
      if (gaps[at] === index) expected.push(insertion.text);
    if (block === undefined) continue;
    const label = block.text.match(LABEL)?.[0];
    if (label === undefined ? blank.has(block.id) : surviving.has(label))
      expected.push(label ?? BLANK);
  }
  const batch = await viewAfter(fixture, [[first, second]]);
  assert.deepEqual(labelsOf(batch.accepted), expected);
  // Where the batch's order is the order one at a time, the accepted
  // paragraphs hold the same words.
  if (isDeepStrictEqual(labelsOf(inOrder.accepted), expected))
    assert.deepEqual(
      batch.accepted.map(blockLabels),
      inOrder.accepted.map(blockLabels),
    );
  const propertiesById = ({ live }: Read) =>
    live.flatMap(({ id, styleId, headingLevel }) =>
      original.has(id) ? [{ id, styleId, headingLevel }] : [],
    );
  assert.deepEqual(propertiesById(batch), propertiesById(inOrder));
  for (const insertion of [first, second])
    assert.deepEqual(
      propertiesOf(batch.live, insertion),
      propertiesOf(inOrder.live, insertion),
      `${insertion.text}: properties`,
    );
};

const insertionsBeside = (ids: readonly string[]) =>
  ids.flatMap((blockId, index) =>
    (["insertBeforeBlock", "insertAfterBlock"] as const).map((type) => ({
      id: `${type}-${index}`,
      type,
      blockId,
      text: `${type} ${index}.`,
    })),
  );

for (const { states, pair, finding } of KNOWN_FAILING_PAIRS)
  expectedFailure(
    finding,
    `${pair.join(", ")} beside paragraphs ${states} apply as one at a time`,
    FINDING_SYMPTOMS[finding],
    async () => {
      const { fixture, ids } = await paragraphsLeftAs(states);
      const insertions = insertionsBeside(ids);
      const [first, second] = pair.map((id) =>
        insertions.find((each) => each.id === id),
      );
      assert.ok(first && second);
      await compareWithOneAtATime(fixture, first, second);
    },
  );

// Deleting the last paragraph leaves the mark of the one before it pending, so
// the words of a kept one join an empty paragraph there.
for (const states of [
  "KDB",
  "KDD",
  "KED",
  "KEB",
  "KEK",
  "DDB",
  "DDD",
  "DED",
  "DKD",
  "EKK",
  "EKD",
  "EDK",
  "EDB",
  "EJK",
  "EJD",
  "JDK",
  "JDD",
])
  test(
    `any two blocks put beside paragraphs ${states} replay in the gaps the batch gives them`,
    { timeout: 120_000 },
    async (t) => {
      const { fixture, ids } = await paragraphsLeftAs(states);
      const insertions = insertionsBeside(ids);
      // A block that would become the last paragraph is refused where a
      // deleted last paragraph leaves a pending property change.
      const placed: typeof insertions = [];
      for (const insertion of insertions) {
        const alone = await openReviewer(fixture);
        const { skipped } = alone.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode: "tracked-changes",
            operations: [insertion],
          },
          { undefinedReferences: "refuse" },
        );
        if (skipped.length === 0) placed.push(insertion);
        else
          assert.deepEqual(
            [
              states.at(-1),
              insertion.type,
              insertion.blockId === ids.at(-1),
              ...skipped.map(({ reason }) => reason),
            ],
            ["D", "insertAfterBlock", true, "pendingParagraphPropertyChange"],
          );
      }
      for (const first of placed)
        for (const second of placed) {
          const known = KNOWN_FAILING_PAIRS.some(
            ({ states: left, pair }) =>
              left === states && pair[0] === first.id && pair[1] === second.id,
          );
          if (first === second || known) continue;
          await t.test(`${first.id}, ${second.id}`, async () => {
            await compareWithReplay(fixture, "tracked-changes", [
              first,
              second,
            ]);
            await compareWithOneAtATime(fixture, first, second);
          });
        }
    },
  );
