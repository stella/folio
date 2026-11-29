import { expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { RELATIONS } from "../test/consumer-scenarios/support/relation-contract";
import {
  eligibleOf,
  emptyRelationLedger,
  formatRelationLedger,
  mergeRelationFiles,
  mergeRelationLedgers,
  outcomeCount,
  recordExample,
  recordOutcome,
} from "../test/consumer-scenarios/support/relation-ledger";

test("eligible is the sum of every outcome over its reasons", () => {
  const ledger = emptyRelationLedger();
  recordOutcome(ledger, "undo", "checked", "equal");
  recordOutcome(ledger, "undo", "checked", "equal");
  recordOutcome(ledger, "undo", "skipped", "nothing applied");
  recordOutcome(ledger, "undo", "refused", "no undo handle");
  recordOutcome(ledger, "undo", "failed", "undo");
  const tally = ledger.relations.undo;
  expect(eligibleOf(tally)).toBe(5);
  expect(outcomeCount(tally, "checked")).toBe(2);
  expect(tally.skipped).toEqual({ "nothing applied": 1 });
});

test("merging adds counts per reason, ors the flags and marks mixed depths", () => {
  const full = emptyRelationLedger("full");
  full.relations.directTracked.enabled = true;
  recordOutcome(full, "directTracked", "tolerated", "finding: a");
  recordExample(full, "directTracked", "first failure");
  const sampled = emptyRelationLedger("sampled");
  sampled.relations.directTracked.enabled = true;
  sampled.relations.directTracked.enforced = true;
  recordOutcome(sampled, "directTracked", "tolerated", "finding: a");
  recordOutcome(sampled, "directTracked", "skipped", "parted");
  const merged = mergeRelationLedgers([full, sampled]);
  expect(merged.depth).toBe("mixed");
  const tally = merged.relations.directTracked;
  expect(tally.enabled).toBe(true);
  expect(tally.enforced).toBe(true);
  expect(tally.tolerated).toEqual({ "finding: a": 2 });
  expect(eligibleOf(tally)).toBe(3);
  expect(merged.examples.directTracked).toEqual(["first failure"]);
  expect(mergeRelationLedgers([full]).depth).toBe("full");
});

test("examples keep the first few failures per relation", () => {
  const ledger = emptyRelationLedger();
  for (let index = 0; index < 8; index += 1)
    recordExample(ledger, "undo", `failure ${String(index)}`);
  expect(ledger.examples.undo).toHaveLength(5);
  expect(ledger.examples.undo?.[0]).toBe("failure 0");
});

test("the table names every relation, its counts and non-checked reasons", () => {
  const ledger = emptyRelationLedger();
  ledger.relations.acceptSuggested.enabled = true;
  recordOutcome(ledger, "acceptSuggested", "checked", "equal");
  recordOutcome(ledger, "acceptSuggested", "skipped", "b");
  recordOutcome(ledger, "acceptSuggested", "skipped", "a");
  recordOutcome(ledger, "acceptSuggested", "skipped", "a");
  const lines = formatRelationLedger(ledger).split("\n");
  expect(lines).toContain(
    "  acceptSuggested (report-only): 4 / 1 / 0 / 0 / 3 / 0",
  );
  expect(lines).toContain("    skipped: a ×2; b ×1");
  expect(lines).not.toContain("    checked: equal ×1");
  for (const relation of RELATIONS.filter((r) => r !== "acceptSuggested"))
    expect(lines).toContain(`  ${relation}: off`);
});

test("the runner merges every process ledger in a directory", () => {
  const dir = mkdtempSync(path.join(tmpdir(), "relation-ledger-"));
  try {
    for (const pid of [1, 2]) {
      const ledger = emptyRelationLedger();
      recordOutcome(ledger, "saveIdempotent", "checked", "equal");
      writeFileSync(
        path.join(dir, `relations-${String(pid)}-0.json`),
        JSON.stringify(ledger),
      );
    }
    writeFileSync(path.join(dir, "coverage-1.json"), "{}");
    const merged = mergeRelationFiles(dir);
    expect(outcomeCount(merged.relations.saveIdempotent, "checked")).toBe(2);
    expect(
      eligibleOf(mergeRelationFiles(path.join(dir, "absent")).relations.undo),
    ).toBe(0);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
