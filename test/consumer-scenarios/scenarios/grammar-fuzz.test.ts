/**
 * Grammar flows: seeded flows on documents drawn from a fixture grammar
 * (support/fixture-spec.ts) with fields, content controls, links,
 * bookmarks, images, headers and footers, sections, moves, merged and nested
 * tables, comment replies and stacked revisions by several authors, and
 * steps that also merge and split cells and resolve one author's or a run
 * of changes.
 *
 * Always: every drawn fixture opens with its paragraphs under their ids, and
 * a grammar flow file stores its fixture by value. Generated runs are opt-in
 * (FOLIO_SCENARIO_GRAMMAR_FUZZ=1) and report-only: a failure is shrunk
 * (steps, operations, fixture, payloads), logged with its marker and written
 * to FOLIO_SCENARIO_GRAMMAR_OUTPUT (an absolute directory) as a failure
 * record holding the minimized flow by value; the run still passes. Runs:
 * FOLIO_SCENARIO_GRAMMAR_RUNS (default 8) seeds from FOLIO_SCENARIO_SEED,
 * FOLIO_SCENARIO_FUZZ_STEPS steps each (default 10).
 */

import assert from "node:assert/strict";
import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";
import { after, test } from "node:test";

import { openReviewer } from "../support/documents.ts";
import { writeFailureRecord } from "../support/failure-fingerprints.ts";
import { renderFixtureSpec, specParaId } from "../support/fixture-render.ts";
import {
  bodyParagraphs,
  drawFixtureSpec,
  fixtureSpecFeatures,
} from "../support/fixture-spec.ts";
import { parseFlowFile } from "../support/flow-file.ts";
import { recordFailure } from "../support/fuzz-loop.ts";
import { describeFlow, FlowError, runFlow } from "../support/fuzz.ts";

const integer = (value: string | undefined, fallback: number): number => {
  const parsed = Number(value);
  return Number.isSafeInteger(parsed) && parsed >= 0 ? parsed : fallback;
};

test("grammar fixtures open with every drawn paragraph under its id", async () => {
  for (const seed of [1, 2, 3, 4, 5, 6]) {
    const spec = drawFixtureSpec(seed);
    const { bytes } = await renderFixtureSpec(spec);
    const reviewer = await openReviewer(bytes);
    const ids = new Set(reviewer.getContent().map((block) => block.id));
    // A vertically merged cell's continuation shows no paragraph of its own.
    const expected = bodyParagraphs(spec)
      .filter((p) => p.content.length > 0)
      .map((p) => specParaId(p.id));
    assert.deepEqual(
      expected.filter((id) => !ids.has(id)),
      [],
      `seed ${seed}: paragraphs missing after open`,
    );
    assert.ok(
      reviewer.getChanges().length > 0,
      `seed ${seed}: the fixture has no tracked change`,
    );
  }
});

test("a grammar flow file stores its fixture by value", async () => {
  // What the step comes to is the generated runs' business, not this test's.
  const flow = await runFlow(7, 1, "random", { generation: "grammar" }).then(
    (run) => run.flow,
    (error: unknown) => {
      if (error instanceof FlowError) return error.flow;
      throw error;
    },
  );
  assert.equal(flow.fixture, "grammar");
  assert.deepEqual(flow.fixtureSpec, drawFixtureSpec(7));
  assert.deepEqual(parseFlowFile(JSON.parse(JSON.stringify(flow))), flow);
});

const ENABLED = process.env["FOLIO_SCENARIO_GRAMMAR_FUZZ"] === "1";
if (!ENABLED) {
  test(
    "generated grammar flows",
    { skip: "Enable FOLIO_SCENARIO_GRAMMAR_FUZZ=1 (report-only)" },
    () => {},
  );
} else {
  const SEED = integer(process.env["FOLIO_SCENARIO_SEED"], 20_261_129);
  const RUNS = integer(process.env["FOLIO_SCENARIO_GRAMMAR_RUNS"], 8);
  const STEPS = integer(process.env["FOLIO_SCENARIO_FUZZ_STEPS"], 10);
  const OUTPUT = process.env["FOLIO_SCENARIO_GRAMMAR_OUTPUT"];
  if (OUTPUT !== undefined && !path.isAbsolute(OUTPUT))
    throw new TypeError("FOLIO_SCENARIO_GRAMMAR_OUTPUT must be absolute");
  const summary = {
    seed: SEED,
    runs: RUNS,
    steps: STEPS,
    passed: 0,
    failed: [] as {
      seed: number;
      fingerprint: string;
      cause: string | undefined;
      replay: string;
    }[],
    features: {} as Record<string, number>,
  };
  for (let run = 0; run < RUNS; run += 1) {
    const seed = SEED + run;
    const { mode } = describeFlow(seed, "random", { generation: "grammar" });
    const features = fixtureSpecFeatures(drawFixtureSpec(seed));
    const repro =
      `FOLIO_SCENARIO_GRAMMAR_FUZZ=1 FOLIO_SCENARIO_GRAMMAR_RUNS=${run + 1} FOLIO_SCENARIO_FUZZ_STEPS=${STEPS} ` +
      `bun scripts/consumer-scenarios.ts --seed '${SEED}' --only '^grammar run ${run} \\(' -- grammar-fuzz.test.ts`;
    test(
      `grammar run ${run} (seed ${seed}): ${mode}, ${STEPS} steps`,
      { timeout: 600_000 },
      async () => {
        for (const feature of features)
          summary.features[feature] = (summary.features[feature] ?? 0) + 1;
        try {
          await runFlow(seed, STEPS, "random", { generation: "grammar" });
          summary.passed += 1;
        } catch (error) {
          if (!(error instanceof FlowError)) throw error;
          const record = await recordFailure(
            error,
            { seed, repro },
            { maxAttempts: 200, seconds: 240 },
          );
          summary.failed.push({
            seed,
            fingerprint: record.marker.fingerprint,
            cause: record.marker.cause?.signature,
            replay: record.replays[0] ?? repro,
          });
          if (OUTPUT !== undefined) writeFailureRecord(OUTPUT, record);
          console.warn(
            `report-only: grammar run ${run} failed; replay: ${repro}`,
          );
        }
      },
    );
  }
  after(async () => {
    console.log(
      `grammar flows: ${summary.passed} passed, ${summary.failed.length} failed of ${RUNS}`,
    );
    if (OUTPUT === undefined) return;
    await mkdir(OUTPUT, { recursive: true });
    await writeFile(
      path.join(OUTPUT, "summary.json"),
      `${JSON.stringify(summary, null, 2)}\n`,
    );
  });
}
