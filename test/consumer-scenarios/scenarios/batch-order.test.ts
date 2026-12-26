/**
 * A batch gives what its operations give one at a time, in the order listed,
 * on the shapes that once depended on another order. Every comparison goes
 * through the contract's own replay (`replayInListedOrder`): the same answer
 * for each operation and the same document, live and accepted.
 */

import assert from "node:assert/strict";
import { test } from "node:test";

import { fromMarkdown } from "@stll/folio-core/markdown";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  hashFolioAIBlockText,
} from "@stll/folio-core/server";

import { applyChecked } from "../support/batch-outcome.ts";
import { FIXTURES, openReviewer, packDocument } from "../support/documents.ts";
import { runFlowFile, vacuousSteps } from "../support/fuzz.ts";
import { compareWithReplay, view } from "../support/listed-replay.ts";
import {
  batchDifferences,
  relationCheckCount,
  skippedForCopies,
} from "../support/metamorphic.ts";
import { type Row, rowsOf } from "../support/oracle.ts";

const MODES = ["direct", "tracked-changes"] as const;
const ORDERS = [
  [0, 1, 2],
  [0, 2, 1],
  [1, 0, 2],
  [1, 2, 0],
  [2, 0, 1],
  [2, 1, 0],
] as const;

/** `operations` in every order. */
const everyOrder = (
  operations: readonly FolioDocumentOperation[],
): FolioDocumentOperation[][] =>
  ORDERS.map((order) => {
    const ordered = order.flatMap((index) => operations.at(index) ?? []);
    assert.equal(ordered.length, operations.length);
    return ordered;
  });

type MixOptions = {
  mode: (typeof MODES)[number];
  order: (typeof ORDERS)[number];
  mirrored: boolean;
  inserted: string;
};

/** Neighbouring edits as one batch and one at a time, in the order listed. */
const compareMix = async ({ mode, order, mirrored, inserted }: MixOptions) => {
  const fixture = await packDocument(
    fromMarkdown(
      ["Alpha.", "Bravo.", "Charlie.", "Delta.", "Echo."].join("\n\n"),
    ),
  );
  const rows = (await openReviewer(fixture)).getContent() as Row[];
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
  await compareWithReplay(
    fixture,
    mode,
    order.flatMap((index) => mix.at(index) ?? []),
  );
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
    const anchor = (await openReviewer(fixture)).getContent().at(0);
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
    await compareWithReplay(
      fixture,
      "direct",
      order.flatMap((index) => operations.at(index) ?? []),
    );
  }
});

test("a table insertion, a paragraph and the deletion of their anchor equal the listed replay in every order", async () => {
  const source = await openReviewer(
    await packDocument(fromMarkdown("Alpha bravo.")),
  );
  const anchor = source.getContent().at(0);
  assert.ok(anchor);
  const split = source.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        { id: "split", type: "splitBlock", blockId: anchor.id, offset: 5 },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  assert.deepEqual(split.skipped, []);
  const fixture = new Uint8Array(await source.toBuffer());
  const splitAnchor = (await openReviewer(fixture)).getContent().at(0);
  assert.ok(splitAnchor);
  for (const operations of everyOrder([
    {
      id: "table",
      type: "insertTable",
      blockId: splitAnchor.id,
      rows: [["Term", "Value"]],
    },
    {
      id: "before",
      type: "insertBeforeBlock",
      blockId: splitAnchor.id,
      text: "Before.",
    },
    { id: "delete", type: "deleteBlock", blockId: splitAnchor.id },
  ]))
    await compareWithReplay(fixture, "tracked-changes", operations);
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

test("a block addressed and taken out in one batch equals the listed replay, in either input order", async () => {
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
  for (const [, address, remove] of cases)
    for (const operations of [
      [address, remove],
      [remove, address],
    ])
      for (const mode of MODES)
        await compareWithReplay(fixture, mode, operations);
});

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
    const [left, divider, right] = (await openReviewer(fixture)).getContent();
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
    const { answers, accepted } = await compareWithReplay(
      fixture,
      "tracked-changes",
      applied,
    );
    assert.deepEqual(answers, ["applied", "applied", "applied"]);
    assert.deepEqual(
      accepted.map(({ text }) => text),
      ["Alpha.", "Left table.", "", "Right table.", "Omega."],
    );
  });
}

for (const deleteAllRows of [false, true]) {
  test(
    deleteAllRows
      ? "a divider before a table whose every row the batch deletes equals the listed replay"
      : "a divider before a table that keeps a row equals the listed replay",
    async () => {
      const fixture = await packDocument(
        fromMarkdown(
          "Alpha.\n\nDivider.\n\n| Header |\n| --- |\n| Body |\n\nOmega.",
        ),
      );
      const [alpha, divider, header, body] = (
        await openReviewer(fixture)
      ).getContent();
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
      const { answers, accepted } = await compareWithReplay(
        fixture,
        "tracked-changes",
        applied,
      );
      assert.ok(answers.every((answer) => answer === "applied"));
      if (!deleteAllRows)
        assert.deepEqual(
          accepted.map(({ text }) => text),
          ["Alpha.", "Inserted", "", "Body", "Omega."],
        );
    },
  );
}

test("a row deletion and an insertion anchored in that row equal the listed replay", async () => {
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

test("a sole paragraph's deletion and a block before it equal the listed replay", async () => {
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

test("a block after a pending join and a split of the paragraph it joins equal the listed replay", async () => {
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
    const { texts } = await compareWithReplay(fixture, mode, [replace, insert]);
    assert.deepEqual(texts.slice(-2), ["Inserted.", "Replaced."]);
    await compareWithReplay(fixture, mode, [before, replace]);
    await compareWithReplay(fixture, mode, [replace, before]);
    await compareWithReplay(fixture, mode, [insert, before, replace]);
  }
});

const TABLE_BETWEEN =
  "Alpha.\n\n| Term | Value |\n| --- | --- |\n| A | B |\n\nOmega.";

test("a cell paragraph's deletion and its row's or table's removal equal the listed replay from every cell", async () => {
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
        const { answers } = await compareWithReplay(fixture, "direct", applied);
        const result = await applyChecked(
          await openReviewer(fixture),
          applied.map(({ type: kind, blockId }) => ({ type: kind, blockId })),
          "direct",
          type,
        );
        assert.equal(
          result.applied.length,
          answers.filter((answer) => answer === "applied").length,
        );
        assert.deepEqual(
          result.issues,
          answers.flatMap((answer, index) =>
            answer === "applied" ? [] : [`op-${index + 1}: ${answer}`],
          ),
        );
      }
    }
  }
});

test("blocks put beside a table from a cell equal the listed replay", async () => {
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
  ])
    for (const mode of MODES)
      await compareWithReplay(fixture, mode, operations);
});

test("blocks beside a table accepting removes equal the listed replay", async () => {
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
  const fixture = new Uint8Array(await source.toBuffer());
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
    await compareWithReplay(fixture, "tracked-changes", operations);
});

test("a block after a paragraph with no words joining one that keeps them equals the listed replay", async () => {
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

test("blocks put on both sides of a paragraph accepting removes whole equal the listed replay", async () => {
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
    for (const mode of MODES)
      await compareWithReplay(fixture, mode, operations);
  }
});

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
  return { fixture, joining, survivor };
};

test("blocks put before the paragraphs of a pending join equal the listed replay", async () => {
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
  }
});

test("blocks after an empty paragraph joining the next and a split of that one equal the listed replay", async () => {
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
  test(`a property edit of the paragraph a wordless one joins and a new block beside it equal the listed replay: ${receiverWords} words`, async () => {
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

for (const mode of ["tracked-changes", "suggested", "direct"] as const)
  for (const joinEndWords of ["kept", "deleted"] as const)
    for (const [edit, change] of Object.entries(JOIN_END_EDITS))
      test(`a block beside a pending join and an edit of its last paragraph equal the listed replay: ${mode}, ${joinEndWords} words, ${edit}`, async () => {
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
              for (const ordered of [
                [insert, operation],
                [operation, insert],
              ]) {
                const { answers } = await compareWithReplay(
                  fixture,
                  mode,
                  ordered,
                );
                if (answers.some((answer) => answer !== "applied")) continue;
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

test("opposite-side gap insertions with a property write on the following block equal the listed replay in every order (#4479)", async () => {
  const fixture = await packDocument(
    fromMarkdown("Scope.\n\nDefinitions.\n\nClosing."),
  );
  const [scope, definitions] = (await openReviewer(fixture)).getContent();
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
  for (const mode of ["direct", "tracked-changes", "suggested"] as const)
    for (const ordered of everyOrder(operations)) {
      const { answers } = await compareWithReplay(fixture, mode, ordered);
      assert.deepEqual(answers, ["applied", "applied", "applied"]);
    }
});

test("direct final deletion with a property edit and insertion on its kept carrier equals the listed replay in every order (#4468)", async () => {
  const fixture = await packDocument(fromMarkdown("Carrier.\n\nFinal."));
  const [carrier, finalBlock] = (await openReviewer(fixture)).getContent();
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
  for (const ordered of everyOrder(operations))
    await compareWithReplay(fixture, "direct", ordered);
});

/** A batch over two paragraphs, applied, and what it is compared with. */
const appliedPair = async (mode: (typeof MODES)[number]) => {
  const before = await openReviewer(
    await packDocument(
      fromMarkdown("Alpha [terms](https://example.com/terms).\n\nBravo."),
    ),
  );
  const [first, second] = before.getContent() as Row[];
  assert.ok(first !== undefined && second !== undefined);
  const operations: FolioDocumentOperation[] = [
    {
      id: "properties",
      type: "setBlockParagraphProperties",
      blockId: first.id,
      properties: { alignment: "right", spacing: { spaceBefore: 240 } },
    },
    {
      id: "format",
      type: "formatRange",
      range: {
        type: "textRange",
        story: "main",
        blockId: first.id,
        startOffset: 0,
        endOffset: 5,
        selectedTextHash: hashFolioAIBlockText("Alpha"),
      },
      formatting: { bold: true },
    },
    {
      id: "comment",
      type: "commentOnBlock",
      blockId: second.id,
      comment: { text: "Which ones?" },
    },
  ];
  const apply = (sent: readonly FolioDocumentOperation[]) => {
    const reviewer = before.fork();
    const batch = {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [...sent],
    };
    const result = reviewer.applyDocumentOperations(batch, {
      snapshot: reviewer.snapshot(),
      undefinedReferences: "refuse",
    });
    assert.deepEqual(result.skipped, []);
    return { reviewer, batch, result };
  };
  const { reviewer, batch, result } = apply(operations);
  return {
    operations,
    reviewer,
    without: (id: string) =>
      apply(operations.filter((operation) => operation.id !== id)).reviewer,
    differencesOf: (after: typeof reviewer) =>
      batchDifferences({
        before,
        after,
        batch,
        result,
        story: { type: "main" },
      }),
  };
};

for (const mode of MODES)
  test(`a ${mode} batch that reports an operation applied and drops it differs from the replay`, async () => {
    const { operations, reviewer, without, differencesOf } =
      await appliedPair(mode);
    assert.deepEqual(await differencesOf(reviewer), []);
    for (const { id } of operations)
      assert.notDeepEqual(await differencesOf(without(id)), [], id);
  });

test("a document that lost one paragraph or run property differs from the replay", async () => {
  const { reviewer, differencesOf } = await appliedPair("direct");
  type Content = ReturnType<
    typeof reviewer.toDocument
  >["package"]["document"]["content"];
  const paragraphOf = (content: Content) => {
    const paragraph = content.at(0);
    assert.ok(paragraph?.type === "paragraph");
    return paragraph;
  };
  /** The reviewer, showing a document changed by `doctor`. */
  const doctored = (doctor: (content: Content) => void) =>
    new Proxy(reviewer, {
      get: (target, key) => {
        if (key === "toDocument")
          return () => {
            const document = structuredClone(target.toDocument());
            doctor(document.package.document.content);
            return document;
          };
        const value: unknown = Reflect.get(target, key, target);
        return typeof value === "function" ? value.bind(target) : value;
      },
    });
  assert.deepEqual(await differencesOf(doctored(() => undefined)), []);
  const losses: Record<string, (content: Content) => void> = {
    alignment: (content) => {
      const { formatting } = paragraphOf(content);
      assert.ok(formatting?.alignment !== undefined);
      delete formatting.alignment;
    },
    spacing: (content) => {
      const { formatting } = paragraphOf(content);
      assert.ok(formatting?.spaceBefore !== undefined);
      delete formatting.spaceBefore;
    },
    "outline level": (content) => {
      const paragraph = paragraphOf(content);
      paragraph.formatting = {
        ...paragraph.formatting,
        outlineLevel: { kind: "heading", level: 2 },
      };
    },
    link: (content) => {
      const paragraph = paragraphOf(content);
      const kept = paragraph.content.filter(({ type }) => type !== "hyperlink");
      assert.notEqual(kept.length, paragraph.content.length);
      paragraph.content = kept;
    },
    "run formatting": (content) => {
      const bold = paragraphOf(content).content.find(
        (item) => item.type === "run" && item.formatting?.bold === true,
      );
      assert.ok(bold?.type === "run");
      delete bold.formatting;
    },
  };
  for (const [name, doctor] of Object.entries(losses))
    assert.notDeepEqual(await differencesOf(doctored(doctor)), [], name);
});

// Deleted directly, a block is gone, and what goes in its place copies the
// neighbour; tracked, the struck block still stands to copy. The comparison of
// the two stops there only where the two blocks give different properties.
for (const { name, fixture, anchor, compared } of [
  {
    name: "the same properties",
    fixture: "plain",
    anchor: "@2",
    compared: true,
  },
  {
    name: "other properties",
    fixture: "directNumbered",
    anchor: "31617F9A",
    compared: false,
  },
] as const)
  test(`tracked and direct edits ${compared ? "are compared" : "part"} where an insertion copies a block with ${name}`, async () => {
    const checks = relationCheckCount("directTracked");
    const parted = skippedForCopies("directTracked");
    const run = await runFlowFile({
      version: 1,
      kind: "random",
      generation: "targeted",
      fixture,
      mode: "tracked-changes",
      seed: 1,
      steps: [
        {
          action: "core batch",
          seed: 1,
          operations: [
            { type: "deleteBlock", blockId: anchor },
            { type: "insertAfterBlock", blockId: anchor, text: "New clause." },
          ],
          atomic: true,
        },
      ],
    });
    assert.deepEqual(vacuousSteps(run), []);
    assert.equal(relationCheckCount("directTracked") > checks, compared);
    assert.equal(skippedForCopies("directTracked") > parted, !compared);
  });
