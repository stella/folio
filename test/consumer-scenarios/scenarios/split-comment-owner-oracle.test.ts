import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

import { parseFlowFile } from "../support/flow-file.ts";
import { runFlowFile, vacuousSteps } from "../support/fuzz.ts";
import {
  assertSavedCommentRangesMatch,
  capture,
  compareComments,
  expectOperation,
  modelOf,
} from "../support/oracle.ts";

const cases = [
  {
    file: "issue-1842-comment-on-split-note-tail.json",
    story: { type: "footnote", noteId: 1 },
    applied: [2, 1, 1],
    replaced: "the",
  },
  {
    file: "issue-1842-comment-on-split-replacement-tail.json",
    story: { type: "main" },
    applied: [1, 1, 1, 1],
    replaced: "Schedule",
  },
] as const;

const readFlow = (file: string) =>
  parseFlowFile(
    JSON.parse(
      readFileSync(new URL(`../flows/${file}`, import.meta.url), "utf8"),
    ),
  );

const appliedCounts = (run: Awaited<ReturnType<typeof runFlowFile>>) =>
  run.effects.map((effect) => {
    assert.equal(effect.type, "batch");
    if (effect.type !== "batch")
      assert.fail("Every saved step must apply a batch");
    return effect.applied;
  });

for (const { file, story, applied, replaced } of cases)
  test(`${file} keeps the replaced words' thread rejectable through the split and the tail deletion`, async () => {
    const flow = readFlow(file);
    let commentId: number | undefined;
    const observed = new Set<number>();
    const run = await runFlowFile(flow, {
      checks: [
        {
          name: "replaced comment ownership",
          check: async ({ flow: current, index }) => {
            if (index < flow.steps.length - 2) return;
            observed.add(index);
            const snapshot = await capture(
              current.reviewer,
              "tracked-changes",
              { story },
            );
            // The comment went with the words the replacement deleted: no
            // accepted owner holds it, and its live thread stays rejectable.
            assert.deepEqual(snapshot.comments, []);
            assert.equal(snapshot.liveComments.length, 1);
            const live = snapshot.liveComments.at(0);
            assert.ok(live);
            assert.equal(live.anchor, replaced);
            commentId ??= live.id;
            assert.equal(live.id, commentId);
          },
        },
      ],
    });
    assert.deepEqual(vacuousSteps(run), []);
    assert.deepEqual(appliedCounts(run), applied);
    assert.deepEqual(
      [...observed],
      [flow.steps.length - 2, flow.steps.length - 1],
    );
  });

test("a differing live locator cannot excuse unrelated accepted comment loss", () => {
  const source = {
    id: "412DDC7F",
    text: "retained prefix",
    kind: "paragraph",
  } as const;
  const tail = { id: "483CD5EB", text: "updated", kind: "paragraph" } as const;
  const model = modelOf([source, tail]);
  expectOperation(model, { type: "deleteBlock", blockId: tail.id });
  const comment = {
    id: 1,
    text: "Keep the prefix",
    anchor: source.text,
    blockId: source.id,
  };
  const live = { ...comment, anchor: tail.text, blockId: tail.id };
  assert.equal(
    compareComments(model, [comment], [], [source], [live], "tracked-changes")
      .length,
    1,
  );
  assert.deepEqual(
    compareComments(
      model,
      [comment],
      [comment],
      [source],
      [live],
      "tracked-changes",
    ),
    [],
  );
});

test("only insertions inside the live range extend the accepted comment", () => {
  const first = { id: "412DDC7F", text: "A", kind: "paragraph" } as const;
  const blank = { ...first, id: "3CEFFC83", text: "" };
  const last = { ...blank, id: "31617F9A" };
  const comment = { id: 1, text: "Check", anchor: "A", blockId: first.id };
  const live = {
    ...comment,
    anchor: "AB",
    range: { start: 0, endBlockId: last.id },
  };
  for (const [blockId, expected] of [
    [blank.id, "AX"],
    [last.id, "A"],
  ] as const) {
    const rows = [first, blank, last];
    const model = modelOf(rows, rows, {
      type: "marked",
      ids: new Set(),
      emptyIds: new Set(),
      deletedContentIds: new Set([last.id]),
    });
    model.mode = "tracked-changes";
    expectOperation(model, { type: "insertAfterBlock", blockId, text: "X" });
    const compare = (anchor: string) =>
      compareComments(
        model,
        [comment],
        [{ ...comment, anchor }],
        rows,
        [live],
        "tracked-changes",
      );
    assert.deepEqual(compare(expected), []);
    assert.equal(compare(expected === "A" ? "AX" : "A").length, 1);
  }
});

test("the marked letter distinguishes repeated quotes in a pending join", () => {
  const source = {
    id: "412DDC7F",
    text: "the tail",
    kind: "paragraph",
  } as const;
  const last = { ...source, id: "31617F9A", text: "." };
  const joined = { ...last, text: source.text + last.text };
  const model = modelOf([joined], [source, last], {
    type: "marked",
    ids: new Set([source.id]),
    emptyIds: new Set(),
  });
  model.mode = "tracked-changes";
  expectOperation(model, {
    type: "replaceInBlock",
    blockId: source.id,
    find: "tail",
    replace: "the Customer",
  });
  expectOperation(model, {
    type: "insertTable",
    blockId: last.id,
    rows: [["A"]],
  });
  const comment = { id: 1, text: "Check", anchor: "t", blockId: joined.id };
  for (const start of [0, 4]) {
    const live = {
      ...comment,
      anchor: "today",
      blockId: source.id,
      range: { start, endBlockId: source.id },
    };
    const compare = (kept: boolean) =>
      compareComments(
        model,
        [comment],
        kept ? [comment] : [],
        [joined],
        [live],
        "tracked-changes",
      );
    assert.deepEqual(compare(start === 0), []);
    assert.equal(compare(start !== 0).length, 1);
  }
});

test("assertSavedCommentRangesMatch fails when live range differs from saved commentRangeStart/End", async () => {
  const flow = readFlow("issue-5127-2a33f95b2ef5aa10.json");
  let checked = false;
  await runFlowFile(flow, {
    checks: [
      {
        name: "saved comment range mismatch fails",
        check: async ({ flow: current, index }) => {
          if (index !== 0) return;
          const bytes = new Uint8Array(await current.reviewer.toBuffer());
          const snapshot = await capture(current.reviewer, "tracked-changes", {
            story: { type: "main" },
          });
          const withRange = snapshot.liveComments.find(
            (comment) => comment.range !== undefined,
          );
          assert.ok(withRange?.range);
          checked = true;
          // Exact live range passes.
          await assertSavedCommentRangesMatch(bytes, { type: "main" }, [
            withRange,
          ]);
          // Wrong start offset fails.
          await assert.rejects(
            assertSavedCommentRangesMatch(bytes, { type: "main" }, [
              {
                ...withRange,
                range: {
                  ...withRange.range,
                  start: withRange.range.start + 1,
                },
              },
            ]),
            /start offset.*differs from saved commentRangeStart/u,
          );
          // Wrong end paragraph fails.
          await assert.rejects(
            assertSavedCommentRangesMatch(bytes, { type: "main" }, [
              {
                ...withRange,
                range: {
                  ...withRange.range,
                  endBlockId: `${withRange.range.endBlockId}-wrong`,
                },
              },
            ]),
            /end paragraph.*differs from saved commentRangeEnd/u,
          );
          // Missing both commentRangeStart and commentRangeEnd fails.
          await assert.rejects(
            assertSavedCommentRangesMatch(bytes, { type: "main" }, [
              {
                ...withRange,
                id: 999_999,
              },
            ]),
            /missing commentRangeStart or commentRangeEnd/u,
          );
        },
      },
    ],
  });
  assert.equal(checked, true);
});

test("compareComments rejects a comment moved to an unrelated paragraph with matching extended quote", () => {
  const row = (id: string, text: string) => ({
    id,
    kind: "paragraph" as const,
    text,
  });
  const rowA = row("A", "A");
  const rowBlank = row("BLANK", "");
  const rowB = row("B", "");
  const rowAX = row("AX", "AX");
  const model = modelOf(
    [rowA, rowBlank, rowB, rowAX],
    [rowA, rowBlank, rowB, rowAX],
    {
      type: "marked",
      ids: new Set(["B"]),
      emptyIds: new Set(["B"]),
      deletedContentIds: new Set(["B"]),
    },
  );
  model.mode = "tracked-changes";
  expectOperation(model, {
    type: "insertAfterBlock",
    blockId: "BLANK",
    text: "X",
  });
  const before = {
    id: 1,
    text: "Note",
    blockId: "A",
    anchor: "A",
  };
  const live = {
    ...before,
    anchor: "AB",
    range: { start: 0, endBlockId: "B" },
  };
  const afterRows = [rowA, row("X", "X"), rowAX];
  // Anchored to surviving A with extended quote "AX": passes.
  assert.deepEqual(
    compareComments(
      model,
      [before],
      [{ id: 1, text: "Note", blockId: "A", anchor: "AX" }],
      afterRows,
      [live],
      "tracked-changes",
    ),
    [],
  );
  // Same ID, body, and quote "AX" anchored to unrelated AX paragraph: must fail.
  const wrongOwner = compareComments(
    model,
    [before],
    [{ id: 1, text: "Note", blockId: "AX", anchor: "AX" }],
    afterRows,
    [live],
    "tracked-changes",
  );
  assert.equal(wrongOwner.length, 1);
});
