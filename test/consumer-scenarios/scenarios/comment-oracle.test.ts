import assert from "node:assert/strict";
import { test } from "node:test";

import { fromMarkdown } from "@stll/folio-core/markdown";
import { createFolioAITextRangeHandle } from "@stll/folio-core/server";

import { FIXTURES, openReviewer, packDocument } from "../support/documents.ts";
import {
  assertRequestedOutcome,
  capture,
  compareComments,
  expectOperation,
  modelOf,
  type Row,
  rowsOf,
} from "../support/oracle.ts";

const row = (id: string, text: string): Row => ({
  id,
  text,
  kind: "paragraph",
});

test("a whole-paragraph rewrite keeps the anchor when a local word edit keeps its suffix", async () => {
  const source = "Agreement supplier notice supplier agreement.";
  const replacement = "Payment supplier clause period.";
  const bytes = await packDocument(fromMarkdown(source));
  for (const mode of ["direct", "tracked-changes"] as const) {
    const reviewer = await openReviewer(bytes);
    const [paragraph] = rowsOf(reviewer);
    assert.ok(paragraph);
    for (const quote of ["Agreement", "Agree"]) {
      const range = createFolioAITextRangeHandle({
        blockId: paragraph.id,
        text: paragraph.text,
        startOffset: 0,
        endOffset: quote.length,
      });
      assert.ok(range);
      const add = reviewer.applyDocumentOperations(
        {
          version: 1,
          mode,
          operations: [
            {
              id: "anchor",
              type: "commentOnRange",
              range,
              comment: { text: quote },
            },
          ],
        },
        { undefinedReferences: "refuse" },
      );
      assert.equal(add.applied.length, 1);
    }
    const pre = await capture(reviewer, mode);
    const edit = {
      id: "rewrite",
      type: "replaceBlock",
      blockId: paragraph.id,
      text: replacement,
    } as const;
    const result = reviewer.applyDocumentOperations(
      {
        version: 1,
        mode,
        operations: [edit],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    assert.equal(result.applied.length, 1);
    const post = await capture(reviewer, mode);
    assert.deepEqual(
      post.comments.map(({ anchor, blockId, text }) => ({
        anchor,
        blockId,
        text,
      })),
      [{ anchor: "Payment", blockId: paragraph.id, text: "Agreement" }],
    );
    await assertRequestedOutcome(reviewer, pre, { applied: [edit] }, mode);
    const retired = pre.comments.find(({ text }) => text === "Agree");
    assert.ok(retired);
    const model = modelOf(pre.rows);
    expectOperation(model, edit);
    assert.match(
      compareComments(
        model,
        pre.comments,
        [...post.comments, retired],
        post.rows,
      ).join("\n"),
      /outlived/u,
    );
  }
});

test("a new comment on a fully replaced range retires in the final suggestion view", () => {
  const source = row("581FD868", "schedule");
  const model = modelOf([source]);
  model.mode = "suggested";
  expectOperation(model, {
    type: "commentOnBlock",
    blockId: source.id,
    quote: source.text,
    comment: { text: "Review" },
  });
  expectOperation(model, {
    type: "replaceInBlock",
    blockId: source.id,
    find: source.text,
    replace: "updated",
  });
  const live = {
    id: 1,
    text: "Review",
    anchor: source.text,
    blockId: source.id,
  };
  const after = [row(source.id, "updated")];
  for (const finalAnchor of [undefined, "updated", null]) {
    const comment = finalAnchor === undefined ? live : { ...live, finalAnchor };
    const problems = compareComments(
      model,
      [],
      [comment],
      after,
      [],
      "suggested",
    );
    if (finalAnchor === null) assert.deepEqual(problems, []);
    else assert.match(problems.join("\n"), /removed comment/u);
  }
});

test("a comment range moved onto a surviving paragraph remains anchored", () => {
  const old = row("old", "Anchor");
  const next = row("next", "survives");
  const model = modelOf([old, next]);
  expectOperation(model, { type: "deleteBlock", blockId: old.id });
  const before = { id: 1, text: "review", anchor: "Anchor", blockId: old.id };

  assert.deepEqual(
    compareComments(
      model,
      [before],
      [{ ...before, blockId: next.id }],
      [next],
      [before],
      "direct",
    ),
    [],
  );
  assert.match(
    compareComments(model, [before], [before], [next], [before], "direct").join(
      "\n",
    ),
    /outlived/u,
  );
});

test("a comment moved onto another deleted paragraph is still an orphan", () => {
  const first = row("first", "Anchor");
  const second = row("second", "gone");
  const third = row("third", "survives");
  const model = modelOf([first, second, third]);
  expectOperation(model, { type: "deleteBlock", blockId: first.id });
  expectOperation(model, { type: "deleteBlock", blockId: second.id });
  const before = { id: 1, text: "review", anchor: "Anchor", blockId: first.id };

  assert.match(
    compareComments(
      model,
      [before],
      [{ ...before, blockId: second.id }],
      [third],
      [before],
      "direct",
    ).join("\n"),
    /outlived/u,
  );
  assert.deepEqual(
    compareComments(
      model,
      [before],
      [{ ...before, blockId: third.id }],
      [third],
      [before],
      "direct",
    ),
    [],
  );
});

test("deleting one part of a split range and editing the rest retires only exhausted comments", () => {
  for (const deletedSide of ["opening", "closing"] as const) {
    const opening = deletedSide === "opening";
    const deleted = row("deleted", opening ? "Service " : " Service");
    const edited = row("edited", opening ? "Agreement term" : "term Agreement");
    const beforeRows = opening ? [deleted, edited] : [edited, deleted];
    for (const survives of [false, true]) {
      const model = modelOf(beforeRows);
      expectOperation(model, {
        type: "replaceInBlock",
        blockId: edited.id,
        find: "Agreement",
        replace: "revised",
      });
      expectOperation(model, { type: "deleteBlock", blockId: deleted.id });
      const covered = survives ? edited.text : "Agreement";
      const anchor = opening ? ` ${covered}` : `${covered} `;
      const before = {
        id: 1,
        text: "review",
        anchor,
        blockId: opening ? deleted.id : edited.id,
      };
      const after = {
        ...before,
        blockId: edited.id,
        anchor: opening ? " term" : "term ",
      };
      const rows = [
        row(edited.id, edited.text.replace("Agreement", "revised")),
      ];
      assert.deepEqual(
        compareComments(model, [before], survives ? [after] : [], rows),
        [],
      );
      assert.equal(
        compareComments(model, [before], survives ? [] : [after], rows).length,
        1,
      );
    }
  }
});

test("migrated comment ranges require a surviving destination over generated ids", () => {
  for (let deleted = 0; deleted < 8; deleted += 1) {
    for (let destination = 0; destination < 8; destination += 1) {
      const deletedRow = row(`deleted-${String(deleted)}`, "Anchor");
      const destinationRow = row(
        `destination-${String(destination)}`,
        "survives",
      );
      const model = modelOf([deletedRow, destinationRow]);
      expectOperation(model, { type: "deleteBlock", blockId: deletedRow.id });
      const before = {
        id: 1,
        text: "review",
        anchor: "Anchor",
        blockId: deletedRow.id,
      };
      const survivor = { ...before, blockId: destinationRow.id };

      assert.deepEqual(
        compareComments(
          model,
          [before],
          [survivor],
          [destinationRow],
          [before],
          "direct",
        ),
        [],
      );
      assert.match(
        compareComments(
          model,
          [before],
          [survivor],
          [],
          [before],
          "direct",
        ).join("\n"),
        /outlived/u,
      );
    }
  }
});

test("a joined comment reads under the last paragraph once the batch deletes it", () => {
  // Live, "Kept. " runs on into "Joined." through a pending paragraph-mark
  // deletion; accepted, they are one paragraph, "joined".
  const joined = row("joined", "Kept. Joined.");
  const closing = row("closing", "Closing.");
  const source = row("source", "Kept. ");
  const live = [source, { ...joined, text: "Joined." }, closing];
  const before = { id: 1, text: "review", anchor: "Kept.", blockId: joined.id };
  const liveBefore = { ...before, blockId: source.id };
  const compare = (deletesClosing: boolean, blockId: string) => {
    const model = modelOf([joined, closing], live);
    if (deletesClosing)
      expectOperation(model, { type: "deleteBlock", blockId: closing.id });
    return compareComments(
      model,
      [before],
      [{ ...before, blockId }],
      deletesClosing ? [{ ...joined, id: closing.id }] : [joined, closing],
      [liveBefore],
      "tracked-changes",
    );
  };

  // Deleting a story's last paragraph keeps its mark: the joined words run
  // into it and read under its id.
  assert.deepEqual(compare(true, closing.id), []);
  assert.match(compare(true, joined.id).join("\n"), /no comment/u);
  // Otherwise they keep the id of the paragraph the join runs into.
  assert.deepEqual(compare(false, joined.id), []);
  assert.match(compare(false, closing.id).join("\n"), /no comment/u);
});

test("a pending join into the first table cell keeps each comment with its own words", () => {
  const source = row("A1000001", "Schedule ");
  const cell: Row = {
    ...row("A1000002", "Term"),
    table: {
      outerTableIndex: 0,
      tableIndex: 0,
      rowIndex: 0,
      cellIndex: 0,
      gridColumnIndex: 0,
      columnSpan: 1,
      rowSpan: 1,
    },
  };
  const accepted = { ...cell, text: source.text + cell.text };
  const model = modelOf([accepted], [source, cell]);
  expectOperation(model, {
    type: "replaceInBlock",
    blockId: cell.id,
    find: "Term",
    replace: "",
  });
  assert.deepEqual(model.unmodelled, []);
  const prefix = { id: 1, text: "keep", anchor: "Schedule", blockId: cell.id };
  const term = { id: 2, text: "remove", anchor: "Term", blockId: cell.id };
  const comments = [prefix, term];
  const live = [{ ...prefix, blockId: source.id }, term];
  const rows = [{ ...accepted, text: source.text }];
  const compare = (after: typeof comments) =>
    compareComments(model, comments, after, rows, live, "tracked-changes");
  assert.deepEqual(compare([prefix]), []);
  assert.match(compare(comments).join("\n"), /outlived/u);
  assert.match(compare([]).join("\n"), /no comment/u);
});

test("a table removal retires the same comments whether or not the table holds merged cells", () => {
  type CellOptions = { rowIndex: number; column: number; columnSpan?: number };
  const cell = (id: string, location: CellOptions): Row => ({
    ...row(id, id),
    table: {
      outerTableIndex: 0,
      tableIndex: 0,
      rowIndex: location.rowIndex,
      cellIndex: location.column,
      gridColumnIndex: location.column,
      columnSpan: location.columnSpan ?? 1,
      rowSpan: 1,
    },
  });
  // The same 2x2 grid, alone or under a heading row spanning both columns:
  // a removal that leaves the heading row alone takes the same cells.
  const grid = (offset: number) =>
    ["a", "b", "c", "d"].map((id, index) =>
      cell(id, { rowIndex: offset + Math.floor(index / 2), column: index % 2 }),
    );
  const plain = grid(0);
  const merged = [
    cell("heading", { rowIndex: 0, column: 0, columnSpan: 2 }),
    ...grid(1),
  ];
  type OutcomesOptions = {
    rows: readonly Row[];
    operation: { type: string; blockId: string };
    mode: "direct" | "tracked-changes";
  };
  const outcomes = ({ rows, operation, mode }: OutcomesOptions) =>
    plain.map(({ id }) => {
      const model = modelOf(rows);
      model.mode = mode;
      expectOperation(model, operation);
      const comment = { id: 1, text: "review", anchor: id, blockId: id };
      return {
        id,
        gone: compareComments(model, [comment], [], [], [comment], mode),
        kept: compareComments(model, [comment], [comment], [], [comment], mode),
      };
    });

  for (const type of ["deleteTableRow", "deleteTableColumn", "deleteTable"])
    for (const { id: blockId } of plain)
      for (const mode of ["direct", "tracked-changes"] as const) {
        const operation = { type, blockId };
        assert.deepEqual(
          outcomes({ rows: merged, operation, mode }),
          outcomes({ rows: plain, operation, mode }),
          JSON.stringify({ ...operation, mode }),
        );
      }
});

test("pending-join replaceRange retires a comment only when its whole commented text is deleted", async () => {
  const setup = async () => {
    const reviewer = await openReviewer(await FIXTURES.tables());
    for (const [index, op] of [
      { id: "s0", type: "deleteBlock" as const, blockId: "3CEFFC83" },
      { id: "s1", type: "mergeBlockWithNext" as const, blockId: "412DDC7F" },
      {
        id: "s2",
        type: "commentOnRange" as const,
        range: createFolioAITextRangeHandle({
          blockId: "412DDC7F",
          text: "Price Schedule",
          startOffset: 6,
          endOffset: 14,
        })!,
        comment: { text: "Check" },
      },
    ].entries()) {
      const res = reviewer.applyDocumentOperations(
        { version: 1, mode: "tracked-changes", operations: [op] },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      assert.deepEqual(res.skipped, [], `setup step ${String(index)}`);
    }
    return reviewer;
  };

  // Positive: replacing the entire commented word "Schedule" (6..14) retires comment 5 on accept.
  {
    const reviewer = await setup();
    const pre = await capture(reviewer, "tracked-changes");
    const op = {
      id: "s3",
      type: "replaceRange" as const,
      range: createFolioAITextRangeHandle({
        blockId: "412DDC7F",
        text: "Price Schedule",
        startOffset: 6,
        endOffset: 14,
      })!,
      replace: "updated",
    };
    const res = reviewer.applyDocumentOperations(
      { version: 1, mode: "tracked-changes", operations: [op] },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    assert.deepEqual(res.skipped, []);
    // Comment 5 is still present before accept.
    assert.equal(reviewer.getComments().length, 1);
    await assertRequestedOutcome(
      reviewer,
      pre,
      { applied: [op] },
      "tracked-changes",
    );
  }

  // Negative 1: comment gone BEFORE accept (suggested mode) must fail the check.
  {
    const reviewer = await setup();
    const pre = await capture(reviewer, "suggested");
    const model = modelOf(pre.rows, pre.liveRows, pre.joinSources);
    model.mode = "suggested";
    const op = {
      id: "s3",
      type: "replaceRange" as const,
      range: createFolioAITextRangeHandle({
        blockId: "412DDC7F",
        text: "Price Schedule",
        startOffset: 6,
        endOffset: 14,
      })!,
      replace: "updated",
    };
    expectOperation(model, op);
    const problems = compareComments(
      model,
      pre.comments,
      [],
      [],
      pre.liveComments,
      "suggested",
    );
    assert.ok(
      problems.some((p) => p.includes("no comment")),
      `expected failure when comment is missing before accept, got ${JSON.stringify(problems)}`,
    );
  }

  // Negative 2: one commented character survives (6..13 leaves "e") -> dropping comment must fail.
  // Negative 3: replacement strictly inside the range (7..13 leaves "S" and "e") -> dropping must fail.
  for (const [startOffset, endOffset, label] of [
    [6, 13, "one commented character survives"],
    [7, 13, "replacement inside the commented range"],
  ] as const) {
    const reviewer = await setup();
    const pre = await capture(reviewer, "tracked-changes");
    const model = modelOf(pre.rows, pre.liveRows, pre.joinSources);
    model.mode = "tracked-changes";
    const op = {
      id: "s3",
      type: "replaceRange" as const,
      range: createFolioAITextRangeHandle({
        blockId: "412DDC7F",
        text: "Price Schedule",
        startOffset,
        endOffset,
      })!,
      replace: "updated",
    };
    expectOperation(model, op);
    const problems = compareComments(
      model,
      pre.comments,
      [],
      [],
      pre.liveComments,
      "tracked-changes",
    );
    assert.ok(
      problems.some((p) => p.includes("no comment")),
      `expected failure for ${label}, got ${JSON.stringify(problems)}`,
    );
  }
});
