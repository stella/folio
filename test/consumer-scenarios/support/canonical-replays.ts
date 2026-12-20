/**
 * Every checked-in flow replayed with every reviewer on the canonical
 * session, through the packed public entry points: each step, save, reopen
 * and resolution is held to the same invariants the default replay holds,
 * and its steps must act as the default replay's do. The scenario files
 * `canonical-flows-*.test.ts` each take one shard of the flows, so the
 * replays run side by side.
 *
 * A flow the canonical session does not pass yet is listed in
 * {@link CANONICAL_REPLAY_GAPS} with why and how it fails; it must still fail
 * that way, so a fix that makes it pass removes it from the list and the
 * flow guards the fix.
 */

import assert from "node:assert/strict";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

import { readFlowDir } from "./corpus.ts";
import { scenarioEngine } from "./documents.ts";
import { runFlowFile, vacuousSteps } from "./fuzz.ts";
import { VACUOUS_CHECKED_IN_FLOWS } from "./known-issues.ts";

const FLOWS_DIR = fileURLToPath(new URL("../flows/", import.meta.url));

type ReplayGap = {
  reason: string;
  /** What the replay's failure says; any other failure is not this gap. */
  symptom: RegExp;
};

/**
 * Checked-in flows the canonical session does not pass yet. Each batch here
 * leaves something else than its operations one at a time in the order
 * listed, beyond their order: the fault its reason names.
 */
export const CANONICAL_REPLAY_GAPS: Readonly<Record<string, ReplayGap>> = {
  "insert-after-deleted-beside-replaced-deleted-4527.json": {
    reason:
      "content: the replaced and the inserted paragraph take the other text in turn",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: block \{"kind":"paragraph","text":"[^"]*today\.Period"/u,
  },
  "issue-1356-311bd9aa53ffb4b4.json": {
    reason: "content: a table lands in the paragraph a pending join runs into",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: block \{"kind":"paragraph","text":"Numbered clause one Unnumbered body text\. Term","table"/u,
  },
  "issue-1356-32ab93066d473a27.json": {
    reason:
      "unmapped yet applied: a table after a paragraph the batch deletes, taking back its split",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:\s+dependent \(two operations name one block\): an operation names a block an earlier one removed/u,
  },
  "issue-3999-207fe53d4eb6bdbb.json": {
    reason: "content: another paragraph mark is pending insertion in turn",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: pending \["paragraphMarkInserted","[^"]*","Invoice[^"]*opens the party\."/u,
  },
  "issue-4050-emptied-survivor-gap.json": {
    reason:
      "content: the closing mark stays pending deletion only in the batch",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: pending \["paragraphMarkDeleted","[^"]*","[^"]*opens the party\."/u,
  },
  "issue-4089-table-after-pending-blank.json": {
    reason:
      "content: a blank paragraph stays in the batch, its mark pending deletion in turn",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: block \{"kind":"paragraph","text":"",[\s\S]*only one at a time: pending \["paragraphMarkDeleted","[^"]*","C"/u,
  },
  "issue-4097-table-before-pending-blank.json": {
    reason:
      "content: a blank paragraph stays in the batch, its mark pending deletion in turn",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: block \{"kind":"paragraph","text":"",[\s\S]*only one at a time: pending \["paragraphMarkDeleted","[^"]*","Unnumbered body text\."/u,
  },
  "issue-4579-insertion-copies-join-end-as-read.json": {
    reason:
      "content: the inserted paragraph keeps the heading style only in the batch",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: block \{"kind":"heading","text":"Party","styleId":"Heading1"/u,
  },
  "issue-4619-insertions-after-commented-join.json": {
    reason:
      "content: the new list paragraph is pending as a property change only in the batch",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: pending \["paragraphPropertiesChanged","[^"]*","Supplier"/u,
  },
  "merge-across-deleted-paragraph-into-inserted-table-4463.json": {
    reason: "content: the joined words run into the table only in the batch",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: block \{"kind":"paragraph","text":"Launch[^"]*Term","table"/u,
  },
  "suggested-insert-after-before-blank-and-final-deletion-4486.json": {
    reason:
      "content: the heading style and pending marks fall on other paragraphs in turn",
    symptom:
      /\[batchSequential\][^\n]*in the order listed:[\s\S]*only in the batch: block \{"kind":"heading","text":"","styleId":"Heading2"/u,
  },
};

/**
 * Checked-in flows whose steps act on nothing on the canonical session where
 * the default replay's do not, and those steps; the rest act as
 * VACUOUS_CHECKED_IN_FLOWS states for the default replay.
 */
export const CANONICAL_VACUOUS_STEPS: Readonly<
  Record<string, readonly number[]>
> = {
  "issue-2222-styled-insert-after-undefined-numbering-level.json": [2],
  // Deleting the emptied last paragraph again removes only that paragraph,
  // not the words a pending join runs into it: it records nothing, so the
  // atomic batch beside it is refused.
  "issue-4013-fb028a9dc6d43cce.json": [1],
  "undefined-numbering-level-projection.json": [1],
};

/** How many scenario files share the canonical replays. */
export const CANONICAL_REPLAY_SHARDS = 4;

/**
 * Register the replays of shard `shard` (0-based) of the checked-in flows,
 * in file order. The scenario file sets `FOLIO_SCENARIO_ENGINE` before it
 * opens anything, since each scenario file runs in its own process.
 */
export const registerCanonicalReplays = (shard: number): void => {
  test("the replays run on the canonical session", () => {
    assert.equal(scenarioEngine(), "canonical");
  });
  const corpus = readFlowDir(FLOWS_DIR).toSorted((left, right) =>
    left.file.localeCompare(right.file),
  );
  for (const [index, { file, flow }] of corpus.entries()) {
    if (index % CANONICAL_REPLAY_SHARDS !== shard) continue;
    const gap = CANONICAL_REPLAY_GAPS[file];
    if (gap === undefined) {
      test(`${file} replays on the canonical session`, async () => {
        const run = await runFlowFile(flow);
        assert.deepEqual(
          vacuousSteps(run),
          CANONICAL_VACUOUS_STEPS[file] ?? VACUOUS_CHECKED_IN_FLOWS[file] ?? [],
          `${file}: the steps that act on nothing on the canonical session are not the ones CANONICAL_VACUOUS_STEPS or VACUOUS_CHECKED_IN_FLOWS lists`,
        );
      });
      continue;
    }
    test(`${file} still fails on the canonical session (${gap.reason})`, async () => {
      await assert.rejects(
        runFlowFile(flow),
        (error) => error instanceof Error && gap.symptom.test(error.message),
        `${file} no longer fails as CANONICAL_REPLAY_GAPS records: remove its entry once it passes`,
      );
    });
  }
  if (shard !== 0) return;
  test("every canonical replay exception names a checked-in flow", () => {
    const files = new Set(readFlowDir(FLOWS_DIR).map(({ file }) => file));
    assert.deepEqual(
      [
        ...Object.keys(CANONICAL_REPLAY_GAPS),
        ...Object.keys(CANONICAL_VACUOUS_STEPS),
      ].filter((file) => !files.has(file)),
      [],
    );
  });
};
