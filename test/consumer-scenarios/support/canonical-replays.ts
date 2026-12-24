/**
 * Every checked-in flow replayed with every reviewer on the canonical
 * session, through the packed public entry points: each step, save, reopen
 * and resolution is held to the same invariants the default replay holds,
 * and its steps must act as the default replay's do. The scenario files
 * `canonical-flows-*.test.ts` each take one shard of the flows, so the
 * replays run side by side.
 */

import assert from "node:assert/strict";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

import { readFlowDir } from "./corpus.ts";
import { scenarioEngine } from "./documents.ts";
import { runFlowFile, vacuousSteps } from "./fuzz.ts";
import { VACUOUS_CHECKED_IN_FLOWS } from "./known-issues.ts";

const FLOWS_DIR = fileURLToPath(new URL("../flows/", import.meta.url));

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
    test(`${file} replays on the canonical session`, async () => {
      const run = await runFlowFile(flow);
      assert.deepEqual(
        vacuousSteps(run),
        CANONICAL_VACUOUS_STEPS[file] ?? VACUOUS_CHECKED_IN_FLOWS[file] ?? [],
        `${file}: the steps that act on nothing on the canonical session are not the ones CANONICAL_VACUOUS_STEPS or VACUOUS_CHECKED_IN_FLOWS lists`,
      );
    });
  }
  if (shard !== 0) return;
  test("every canonical replay exception names a checked-in flow", () => {
    const files = new Set(readFlowDir(FLOWS_DIR).map(({ file }) => file));
    assert.deepEqual(
      Object.keys(CANONICAL_VACUOUS_STEPS).filter((file) => !files.has(file)),
      [],
    );
  });
};
