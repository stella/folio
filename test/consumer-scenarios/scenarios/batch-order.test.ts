import assert from "node:assert/strict";
import { test } from "node:test";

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
import {
  directNumberedDocument,
  FIXTURES,
  openReviewer,
  packDocument,
} from "../support/documents.ts";
import { listedOrderGap } from "../support/listed-order-families.ts";
import { restate } from "../support/metamorphic.ts";
import {
  applyChecked,
  assertRequestedOutcome,
  capture,
  markDeletedIds,
  markInsertedIds,
  type Row,
  rowsOf,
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
  rowsOf(reviewer).map(
    ({ text, kind, styleId, headingLevel, listReference }) => ({
      text,
      kind,
      styleId,
      headingLevel,
      listReference,
    }),
  );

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
    snapshot: batch.snapshot(),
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
      { snapshot: sequential.snapshot(), undefinedReferences: "refuse" },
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
      snapshot: batch.snapshot(),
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
      result.skipped.every(({ reason }) => reason === "removedContent"),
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
        { snapshot: sequential.snapshot(), undefinedReferences: "refuse" },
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
  const contentHashOf = () => undefined;

  assert.equal(
    restate({
      operation: { ...base, styleId: "Heading1" },
      preRows,
      rows,
      contentHashOf,
    }),
    null,
  );
  assert.equal(
    restate({
      operation: { ...base, preserveFormatting: false },
      preRows,
      rows,
      contentHashOf,
    }),
    null,
  );
  assert.equal(
    restate({ operation: base, preRows, rows, contentHashOf })?.type,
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
        { snapshot: sequential.snapshot(), undefinedReferences: "refuse" },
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
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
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
            { snapshot: sequential.snapshot(), undefinedReferences: "refuse" },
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
    { snapshot: batched.snapshot(), undefinedReferences: "refuse" },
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
      { snapshot: sequential.snapshot(), undefinedReferences: "refuse" },
    );
    assert.deepEqual(replayed.skipped, [], `${mode}: one at a time`);
  }
  assert.deepEqual(view(sequential), view(batched), mode);
  return view(batched).map(({ text }) => text);
};

/** What a merge can ask of the joined paragraph, by the numbering it leaves. */
const MERGED_PROPERTIES = {
  kept: undefined,
  styled: { styleId: "Heading2" },
  unstyled: { styleId: null },
  unnumbered: { numbering: { kind: "none" } },
  deeper: { numbering: { kind: "levelOnly", ilvl: 1 } },
  styledAndUnnumbered: { styleId: "Heading2", numbering: { kind: "none" } },
  styledAndDeeper: {
    styleId: "Heading2",
    numbering: { kind: "levelOnly", ilvl: 1 },
  },
  styledAndListed: {
    styleId: "Heading2",
    numbering: { kind: "newList", format: "numbered" },
  },
} as const;

/** The edits that leave the paragraph before a merge as it stands. */
const PARAGRAPH_BEFORE = {
  kept: [],
  goesWhole: [{ mode: "tracked-changes", type: "deleteBlock" }],
  joinsEmpty: [
    { mode: "direct", type: "replaceBlock", text: "" },
    { mode: "tracked-changes", type: "mergeBlockWithNext" },
  ],
  joinsWords: [{ mode: "tracked-changes", type: "mergeBlockWithNext" }],
} as const;

for (const name of ["styleNumbered", "directNumbered"] as const)
  for (const [before, edits] of Object.entries(PARAGRAPH_BEFORE))
    test(`generated merges with stated properties and a block before them match replay and the requested outcome: ${name}, the paragraph before ${before}`, async () => {
      const source = await openReviewer(await FIXTURES[name]());
      const rows = rowsOf(source);
      const ids = rows.map(({ id }) => id);
      const met = new Set<string>();
      for (const [at, blockId] of ids.entries()) {
        const previous = ids[at - 1];
        if (previous === undefined || at + 1 >= ids.length) continue;
        // One paragraph of each style and numbering says it for the others.
        const target = JSON.stringify([
          rows[at]?.styleId,
          rows[at]?.listReference?.level,
        ]);
        if (met.has(target)) continue;
        met.add(target);
        const prepared = await openReviewer(await FIXTURES[name]());
        const stands = edits.every(
          ({ mode, ...edit }) =>
            prepared.applyDocumentOperations(
              {
                version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                mode,
                operations: [{ id: "before", blockId: previous, ...edit }],
              },
              { snapshot: prepared.snapshot(), undefinedReferences: "refuse" },
            ).skipped.length === 0,
        );
        assert.ok(stands, `${name} ${blockId}: ${before}`);
        const fixture = new Uint8Array(await prepared.toBuffer());
        prepared.rejectAll();
        const rejected = view(prepared);
        for (const [asked, properties] of Object.entries(MERGED_PROPERTIES)) {
          const merge: FolioDocumentOperation = {
            id: "merge",
            type: "mergeBlockWithNext",
            blockId,
            ...(properties && { mergedParagraphProperties: properties }),
          };
          const insert: FolioDocumentOperation = {
            id: "insert",
            type: "insertBeforeBlock",
            blockId,
            text: "Inserted.",
          };
          for (const operations of [
            [insert, merge],
            [merge, insert],
          ]) {
            const context = `${name} ${before} ${blockId} ${asked}`;
            const reviewer = await openReviewer(fixture);
            const { applied } = await applyChecked(
              reviewer,
              operations,
              "tracked-changes",
              context,
            );
            assert.equal(applied.length, operations.length, context);
            reviewer.rejectAll();
            assert.deepEqual(view(reviewer), rejected, context);
            await compareWithReplay(fixture, "tracked-changes", operations);
          }
        }
      }
      assert.ok(met.size > 1, "too few paragraphs to merge");
    });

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
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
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
          { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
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
    { snapshot: source.snapshot(), undefinedReferences: "refuse" },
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

test("restoring the final words before insertion keeps the new block between the joined paragraphs", async () => {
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
    { snapshot: source.snapshot(), undefinedReferences: "refuse" },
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
    const restored = await compareWithReplay(fixture, mode, [replace, insert]);
    assert.deepEqual(restored.slice(-2), ["Inserted.", "Replaced."]);
    await compareWithReplay(fixture, mode, [before, replace]);
    await compareWithReplay(fixture, mode, [replace, before]);
    await compareWithReplay(fixture, mode, [insert, before, replace]);
  }
});

const TABLE_BETWEEN =
  "Alpha.\n\n| Term | Value |\n| --- | --- |\n| A | B |\n\nOmega.";

test("a removal runs at the table or row boundary regardless of which cell names it", async () => {
  const fixture = await packDocument(fromMarkdown(TABLE_BETWEEN));
  const rows = (await openReviewer(fixture)).getContent() as Row[];
  const cells = rows.filter(({ table }) => table !== undefined);
  const first = cells.at(0);
  assert.ok(first);
  const deletion: FolioDocumentOperation = {
    id: "paragraph",
    type: "deleteBlock",
    blockId: first.id,
  };
  for (const type of ["deleteTable", "deleteTableRow"] as const) {
    for (const anchor of cells) {
      if (
        type === "deleteTableRow" &&
        first.table?.rowIndex !== anchor.table?.rowIndex
      )
        continue;
      const removal = { id: "structure", type, blockId: anchor.id };
      for (const applied of [
        [deletion, removal],
        [removal, deletion],
      ]) {
        const groups = sequentialGroups({
          applied,
          preRows: rows,
          mode: "direct",
        });
        assert.deepEqual(groups, [[deletion], [removal]]);
        await compareWithReplay(fixture, "direct", applied);
        const result = await applyChecked(
          await openReviewer(fixture),
          applied.map(({ type: kind, blockId }) => ({ type: kind, blockId })),
          "direct",
          type,
        );
        assert.equal(result.applied.length, 2);
        assert.deepEqual(result.issues, []);
      }
    }
  }
});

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
    { snapshot: source.snapshot(), undefinedReferences: "refuse" },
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
    { snapshot: source.snapshot(), undefinedReferences: "refuse" },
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
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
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
    { snapshot: source.snapshot(), undefinedReferences: "refuse" },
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
          { snapshot: source.snapshot(), undefinedReferences: "refuse" },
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
  "removedContent",
  "pendingParagraphMarkDeletion",
  "noopOperation",
  "missingFind",
  "pendingParagraphPropertyChange",
]);

for (const mode of ["tracked-changes", "suggested", "direct"] as const)
  for (const joinEndWords of ["kept", "deleted"] as const)
    for (const [edit, change] of Object.entries(JOIN_END_EDITS))
      test(`a block beside a pending join replays at the same gap as the batch: ${mode}, ${joinEndWords} words, ${edit}`, async () => {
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
              { snapshot: source.snapshot(), undefinedReferences: "refuse" },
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
            for (const insert of inserts) {
              // Declared, not inferred: the loop's flow analysis resolves the
              // overloaded apply below, which reads `ordered` again.
              const orders: FolioDocumentOperation[][] = [
                [insert, operation],
                [operation, insert],
              ];
              for (const ordered of orders) {
                const probe = await openReviewer(fixture);
                const { skipped } = probe.applyDocumentOperations(
                  {
                    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                    mode,
                    operations: ordered,
                  },
                  { snapshot: probe.snapshot(), undefinedReferences: "refuse" },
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
        { snapshot: batched.snapshot(), undefinedReferences: "refuse" },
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
          { snapshot: replayed.snapshot(), undefinedReferences: "refuse" },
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
      { snapshot: batched.snapshot(), undefinedReferences: "refuse" },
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
        { snapshot: replayed.snapshot(), undefinedReferences: "refuse" },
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

test("empty mergedParagraphProperties follows the product !== undefined rule in sequentialGroups and is rejected by batch validation", async () => {
  const preRows: Row[] = [
    { id: "A", text: "First.", kind: "paragraph" },
    { id: "B", text: "Second.", kind: "paragraph" },
    { id: "C", text: "Third.", kind: "paragraph" },
  ];
  const insert = {
    id: "ins",
    type: "insertBeforeBlock" as const,
    blockId: "B",
    text: "Inserted.",
  };
  const mergeEmpty = {
    id: "m",
    type: "mergeBlockWithNext" as const,
    blockId: "B",
    mergedParagraphProperties: {},
  };
  const groups = sequentialGroups({
    mode: "tracked-changes",
    preRows,
    joinsInto: pendingJoinTargets({
      rows: preRows,
      markDeleted: new Set(["A"]),
      wordsDeleted: new Set(),
    }),
    applied: [insert, mergeEmpty],
  });
  assert.deepEqual(
    groups.flat().map(({ id }) => id),
    ["m", "ins"],
  );

  const reviewer = await openReviewer(
    await packDocument(fromMarkdown("First.\n\nSecond.")),
  );
  const firstId = reviewer.getContent()[0]?.id;
  assert.ok(firstId);
  assert.throws(
    () =>
      reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: [
            {
              id: "m",
              type: "mergeBlockWithNext",
              blockId: firstId,
              mergedParagraphProperties: {},
            },
          ],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      ),
    /expected at least one property to set/,
  );
});

test("the planned merge separates only surviving words and keeps its properties", () => {
  const remove = { id: "remove", type: "deleteBlock", blockId: "B" };
  const join = {
    id: "join",
    type: "mergeBlockWithNext",
    blockId: "A",
    separator: " / ",
    mergedParagraphProperties: { spacing: { spaceAfter: 120 } },
  };
  const applied = [remove, join];
  const replay = (ids: string[]) =>
    sequentialGroups({
      mode: "tracked-changes",
      preRows: ids.map((id) => ({ id, text: id, kind: "paragraph" })),
      applied,
    })
      .flat()
      .find(({ id }) => id === join.id);
  const { separator, ...withoutSeparator } = join;
  assert.deepEqual(replay(["A", "B"]), withoutSeparator);
  assert.deepEqual(replay(["A", "B", "C"]), join);
  assert.equal(applied[1], join);
  assert.equal(join.separator, separator);
});

test("direct and tracked batches both omit the separator when the final paragraph goes, and a wrong result fails the check", async () => {
  const bytes = await packDocument(fromMarkdown("First.\n\nLast."));
  for (const mode of ["direct", "tracked-changes"] as const) {
    const reviewer = await openReviewer(bytes);
    const [first, last] = reviewer.getContent();
    assert.ok(first && last);
    const ops: FolioDocumentOperation[] = [
      { id: "del", type: "deleteBlock", blockId: last.id },
      {
        id: "join",
        type: "mergeBlockWithNext",
        blockId: first.id,
        separator: " / ",
      },
    ];
    const batchResult = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: ops,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    const batchText = reviewer.getContent()[0]?.text;
    assert.equal(batchText, "First.");
    if (mode === "direct") {
      assert.equal(batchResult.applied.length, 1);
      continue;
    }
    assert.deepEqual(batchResult.skipped, []);
    assert.equal(batchResult.applied.length, 2);

    // Replaying the planned sequentialGroups reproduces "First.", so a
    // deliberately wrong result ("First. / ") turns the check red.
    const sequential = await openReviewer(bytes);
    const groups = sequentialGroups({
      mode,
      preRows: [
        { id: first.id, text: first.text, kind: "paragraph" },
        { id: last.id, text: last.text, kind: "paragraph" },
      ],
      applied: ops,
    });
    for (const group of groups) {
      assert.deepEqual(
        sequential.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode,
            operations: group as FolioDocumentOperation[],
          },
          { snapshot: sequential.snapshot(), undefinedReferences: "refuse" },
        ).skipped,
        [],
      );
    }
    const expectedText = sequential.getContent()[0]?.text;
    assert.equal(batchText, expectedText);
    assert.throws(() => assert.equal("First. / ", expectedText));
  }
});

test("listedOrderGap skips pre-batch pending-deleted paragraphs in distance, not live or same-batch deletions", async () => {
  const rows: Row[] = [
    { id: "A", text: "First.", kind: "paragraph" },
    { id: "D", text: "Pending.", kind: "paragraph" },
    { id: "B", text: "Third.", kind: "paragraph" },
    { id: "C", text: "Fourth.", kind: "paragraph" },
  ];
  const ops = [
    { id: "m", type: "mergeBlockWithNext", blockId: "A", separator: " " },
    { id: "ins", type: "insertAfterBlock", blockId: "B", text: "Added." },
  ];
  // Pre-batch pending deletion on D makes A -> B distance "next".
  assert.equal(
    listedOrderGap({
      operations: ops,
      rows,
      mode: "tracked-changes",
      inBody: true,
      retracted: new Set(),
      pendingDeleted: new Set(["D"]),
      difference: "document",
    }),
    "edit after a join reads the paragraphs before it",
  );
  // Negative 1: live paragraph D in between stays "later" -> null (red).
  assert.equal(
    listedOrderGap({
      operations: ops,
      rows,
      mode: "tracked-changes",
      inBody: true,
      retracted: new Set(),
      pendingDeleted: new Set(),
      difference: "document",
    }),
    null,
  );
  // Negative 2: D deleted in the SAME batch does not count as pending before the batch -> null (red).
  assert.equal(
    listedOrderGap({
      operations: [
        { id: "delD", type: "deleteBlock", blockId: "D" },
        ops[0]!,
        ops[1]!,
      ],
      rows,
      mode: "tracked-changes",
      inBody: true,
      retracted: new Set(),
      pendingDeleted: new Set(),
      difference: "document",
    }),
    null,
  );
  // Negative 3: a wrong placement (putting "Added." after Fourth instead of
  // joining with First) fails the real planned relation check.
  const base = await openReviewer(
    await packDocument(fromMarkdown("Second.\n\nThird.\n\nFourth.")),
  );
  const [second, third, fourth] = base.getContent();
  assert.ok(second && third && fourth);
  await applyChecked(
    base,
    [
      { id: "d1", type: "deleteBlock", blockId: second.id },
      { id: "d2", type: "deleteBlock", blockId: third.id },
      {
        id: "pre-ins",
        type: "insertBeforeBlock",
        blockId: second.id,
        text: "First.",
      },
    ],
    "tracked-changes",
    "mark pending deletions and insert First before the batch",
  );
  const first = base.getContent().find((b) => b.text === "First.");
  assert.ok(first);
  const bytes = new Uint8Array(await base.toBuffer());
  const stepOps = [
    { id: "m", type: "mergeBlockWithNext", blockId: first.id, separator: " " },
    {
      id: "ins",
      type: "insertAfterBlock",
      blockId: third.id,
      text: "Added.",
    },
  ];
  const batched = await openReviewer(bytes, "Second Reviewer");
  const preRows = rowsOf(batched);
  await applyChecked(batched, stepOps, "tracked-changes", "planned batch");
  const planned = await openReviewer(bytes, "Second Reviewer");
  const groups = sequentialGroups({
    mode: "tracked-changes",
    preRows,
    joinsInto: pendingJoinTargets({
      rows: preRows,
      markDeleted: markDeletedIds(planned),
      wordsDeleted: wordsDeletedIds(planned),
    }),
    applied: stepOps,
  });
  for (const group of groups) {
    await applyChecked(planned, group, "tracked-changes", "planned group");
  }
  assert.deepEqual(view(batched), view(planned));
  batched.acceptAll();
  planned.acceptAll();
  assert.deepEqual(
    rowsOf(planned).map((r) => r.text),
    ["First. Added.", "Fourth."],
  );
  // Same words, wrong placement ("Added." after Fourth instead of merged with First).
  const wrongPlace = await openReviewer(bytes, "Second Reviewer");
  await applyChecked(
    wrongPlace,
    [
      stepOps[0]!,
      {
        id: "ins",
        type: "insertAfterBlock",
        blockId: fourth.id,
        text: "Added.",
      },
    ],
    "tracked-changes",
    "wrong placement after Fourth",
  );
  wrongPlace.acceptAll();
  assert.deepEqual(
    rowsOf(wrongPlace).map((r) => r.text),
    ["First. Fourth.", "Added."],
  );
  assert.throws(() => assert.deepEqual(view(wrongPlace), view(planned)));
});

test("listedOrderGap narrows delete-previous tableAfter to tracked-changes and delete-same insertAfter to reviewed", async () => {
  const rows: Row[] = [
    { id: "A", text: "First.", kind: "paragraph" },
    { id: "B", text: "", kind: "listItem" },
    { id: "C", text: "Last.", kind: "paragraph" },
  ];
  const deletePrevTable = [
    { id: "delC", type: "deleteBlock", blockId: "C" },
    { id: "tblB", type: "insertTable", blockId: "B", rows: [["Term"]] },
  ];
  // Positive: delete previous -> tableAfter matches in tracked-changes (body).
  assert.equal(
    listedOrderGap({
      operations: deletePrevTable,
      rows,
      mode: "tracked-changes",
      inBody: true,
      retracted: new Set(),
      difference: "document",
    }),
    "insertion beside a deleted paragraph",
  );
  // Negative (non-empty B): same pair in tracked-changes body stays null (red) when B holds words.
  assert.equal(
    listedOrderGap({
      operations: deletePrevTable,
      rows: [
        { id: "A", text: "First." },
        { id: "B", text: "Middle." },
        { id: "C", text: "Last." },
      ],
      mode: "tracked-changes",
      inBody: true,
      retracted: new Set(),
      difference: "document",
    }),
    null,
  );
  // Negative (other modes & container): stays null (red) in suggested, direct, and table cell.
  for (const [mode, inBody] of [
    ["suggested", true],
    ["direct", true],
    ["tracked-changes", false],
  ] as const) {
    assert.equal(
      listedOrderGap({
        operations: deletePrevTable,
        rows,
        mode,
        inBody,
        retracted: new Set(),
        difference: "document",
      }),
      null,
      `delete previous -> tableAfter must stay red in ${mode} (inBody=${String(inBody)})`,
    );
  }

  const deleteSameInsertAfter = [
    { id: "delB", type: "deleteBlock", blockId: "B" },
    { id: "insB", type: "insertAfterBlock", blockId: "B", text: "Added." },
  ];
  // Positive: delete same -> insertAfter matches in reviewed (suggested and tracked-changes).
  for (const mode of ["suggested", "tracked-changes"] as const) {
    assert.equal(
      listedOrderGap({
        operations: deleteSameInsertAfter,
        rows,
        mode,
        inBody: true,
        retracted: new Set(),
        difference: "document",
      }),
      "insertion beside a deleted paragraph",
    );
  }
  // Negative (other distance): delete previous -> insertAfter stays null (red) in suggested.
  assert.equal(
    listedOrderGap({
      operations: [
        { id: "delC", type: "deleteBlock", blockId: "C" },
        { id: "insB", type: "insertAfterBlock", blockId: "B", text: "Added." },
      ],
      rows,
      mode: "suggested",
      inBody: true,
      retracted: new Set(),
      difference: "document",
    }),
    null,
  );

  // Negative (wrong planned result): batch must still match its planned-order replay.
  const base = await openReviewer(await FIXTURES.lists());
  const emptySetup = base.applyDocumentOperations(
    {
      version: 1,
      mode: "tracked-changes",
      operations: [
        {
          id: "clear",
          type: "replaceRange",
          range: {
            type: "textRange",
            story: "main",
            blockId: "1BF99289",
            startOffset: 0,
            endOffset: 26,
            selectedTextHash: "hgzr37t",
          },
          replace: "",
        },
      ],
    },
    { snapshot: base.snapshot(), undefinedReferences: "refuse" },
  );
  assert.deepEqual(emptySetup.skipped, []);
  assert.deepEqual(base.acceptAll().skipped, []);
  const bytes = new Uint8Array(await base.toBuffer());

  const batchDoc = await openReviewer(bytes);
  const plannedDoc = await openReviewer(bytes);
  const wrongDoc = await openReviewer(bytes);
  const tableOp = {
    id: "tbl",
    type: "insertTable" as const,
    blockId: "1BF99289",
    rows: [["Term", "Value"]],
  };
  const delOp = {
    id: "del",
    type: "deleteBlock" as const,
    blockId: "79D25458",
  };
  assert.deepEqual(
    batchDoc.applyDocumentOperations(
      { version: 1, mode: "tracked-changes", operations: [delOp, tableOp] },
      { snapshot: batchDoc.snapshot(), undefinedReferences: "refuse" },
    ).skipped,
    [],
  );
  for (const op of [tableOp, delOp]) {
    assert.deepEqual(
      plannedDoc.applyDocumentOperations(
        { version: 1, mode: "tracked-changes", operations: [op] },
        { snapshot: plannedDoc.snapshot(), undefinedReferences: "refuse" },
      ).skipped,
      [],
    );
  }
  // Deliberately wrong planned result (listed order: delete before table) differs from batch.
  for (const op of [delOp, tableOp]) {
    assert.deepEqual(
      wrongDoc.applyDocumentOperations(
        { version: 1, mode: "tracked-changes", operations: [op] },
        { snapshot: wrongDoc.snapshot(), undefinedReferences: "refuse" },
      ).skipped,
      [],
    );
  }
  const texts = (rev: Awaited<ReturnType<typeof openReviewer>>) => {
    rev.acceptAll();
    return rowsOf(rev).map((r) => `${r.kind}:${r.text}`);
  };
  const batchTexts = texts(batchDoc);
  const plannedTexts = texts(plannedDoc);
  const wrongTexts = texts(wrongDoc);
  assert.deepEqual(batchTexts, plannedTexts);
  assert.throws(() => assert.deepEqual(wrongTexts, plannedTexts));
});

test("tracked merge across a foreign inserted mark follows planned right-to-left order", async () => {
  const base = await openReviewer(await directNumberedDocument());
  const initialRows = rowsOf(base);
  const last = initialRows.at(-1);
  const previous = initialRows.at(-2);
  assert.ok(last?.listReference && previous?.kind === "paragraph");
  await applyChecked(
    base,
    [
      {
        id: "add",
        type: "insertAfterBlock",
        blockId: last.id,
        text: "Payment",
      },
    ],
    "tracked-changes",
    "extend the list",
  );
  const bytes = new Uint8Array(await base.toBuffer());
  const operations = [
    { id: "m0", type: "mergeBlockWithNext", blockId: previous.id },
    {
      id: "m1",
      type: "mergeBlockWithNext",
      blockId: last.id,
      mergedParagraphProperties: {
        numbering: {
          kind: "reference",
          numId: last.listReference.numId,
          ilvl: last.listReference.level,
        },
      },
    },
  ];
  const batched = await openReviewer(bytes, "Second Reviewer");
  const preRows = rowsOf(batched);
  const inserted = markInsertedIds(batched, { type: "main" });
  assert.ok(inserted.has(last.id));
  const pre = await capture(batched, "tracked-changes");
  const outcome = await applyChecked(
    batched,
    operations,
    "tracked-changes",
    "planned merge chain",
  );
  assert.deepEqual(outcome.applied, ["m0", "m1"]);

  const plannedGroups = sequentialGroups({
    applied: operations,
    preRows,
    mode: "tracked-changes",
    markInserted: inserted,
  });
  const planned = await openReviewer(bytes, "Second Reviewer");
  for (const group of plannedGroups) {
    const step = await applyChecked(
      planned,
      group,
      "tracked-changes",
      "planned group",
    );
    assert.equal(step.applied.length, group.length);
  }
  assert.deepEqual(view(batched), view(planned));
  assert.deepEqual(batched.acceptAll().skipped, []);
  assert.equal(rowsOf(batched).at(-1)?.kind, "paragraph");

  const listed = await openReviewer(bytes, "Second Reviewer");
  for (const operation of operations) {
    const step = await applyChecked(
      listed,
      [operation],
      "tracked-changes",
      "listed step",
    );
    assert.deepEqual(step.applied, [operation.id]);
  }
  await assert.rejects(
    () =>
      assertRequestedOutcome(
        listed,
        pre,
        { applied: operations },
        "deliberately wrong listed-order result must fail the oracle",
      ),
    /kind is "listItem", expected "paragraph"/,
  );
  assert.deepEqual(listed.acceptAll().skipped, []);
  assert.equal(rowsOf(listed).at(-1)?.kind, "listItem");

  assert.equal(
    listedOrderGap({
      operations,
      rows: preRows,
      mode: "tracked-changes",
      inBody: true,
      retracted: new Set(),
      markInserted: inserted,
      difference: "document",
    }),
    "edit after a join reads the paragraphs before it",
  );
  assert.equal(
    listedOrderGap({
      operations,
      rows: preRows,
      mode: "tracked-changes",
      inBody: true,
      retracted: new Set(),
      markInserted: new Set(),
      difference: "document",
    }),
    null,
  );
});
