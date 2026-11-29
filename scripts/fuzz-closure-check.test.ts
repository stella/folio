import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { counterexampleDigest } from "../test/replay-command";
import {
  closedIssues,
  closureCommands,
  digestOfStringified,
  evidenceFor,
  freshSeeds,
} from "./fuzz-closure-check";

const SEEDS =
  "test/property-seeds/packages%2Fcore%2Fsrc%2Fai-edits%2Flaw.property.test.ts.json";
const value = [{ operations: [{ type: "insertText" }] }, 3];
const counterexample = fc.stringify(value);
const pin = (overrides: Record<string, unknown> = {}) => ({
  seed: 11,
  path: "4:2",
  digest: counterexampleDigest(value),
  counterexample,
  note: "#3783: keep the paragraph a batch splits",
  date: "2026-11-29",
  ...overrides,
});
const registry = (pins: unknown[]) =>
  JSON.stringify({ "a law": pins }, null, 2);

describe("closure claims", () => {
  test("closing keywords name the issues a pull request closes", () => {
    expect(
      closedIssues(
        "Fixes #3783, closes stella/folio#12 and resolved: #7; see #99",
      ),
    ).toEqual([3783, 12, 7]);
  });

  test("the digest of a stored counterexample is the replay digest of its value", () => {
    expect(digestOfStringified(counterexample)).toBe(
      counterexampleDigest(value),
    );
  });
});

describe("closure evidence", () => {
  test("a new pin naming the issue, with path, digest and value, is evidence", () => {
    const { evidence, problems } = evidenceFor(3783, {
      seeds: [{ file: SEEDS, before: registry([]), after: registry([pin()]) }],
      flows: [],
    });
    expect(problems).toEqual([]);
    expect(evidence).toHaveLength(1);
    expect(evidence[0]).toMatchObject({
      kind: "pin",
      testFile: "packages/core/src/ai-edits/law.property.test.ts",
      property: "a law",
    });
  });

  test("a pin without its value, with a wrong digest or already in the base is not", () => {
    const cases = [
      pin({ counterexample: undefined }),
      pin({ digest: "00000000" }),
    ];
    for (const candidate of cases) {
      const { evidence, problems } = evidenceFor(3783, {
        seeds: [{ file: SEEDS, before: null, after: registry([candidate]) }],
        flows: [],
      });
      expect(evidence).toEqual([]);
      expect(problems).toHaveLength(1);
    }
    const unchanged = evidenceFor(3783, {
      seeds: [
        { file: SEEDS, before: registry([pin()]), after: registry([pin()]) },
      ],
      flows: [],
    });
    expect(unchanged.evidence).toEqual([]);
  });

  test("a pin for another issue is not evidence for this one", () => {
    expect(
      evidenceFor(42, {
        seeds: [{ file: SEEDS, before: null, after: registry([pin()]) }],
        flows: [],
      }).evidence,
    ).toEqual([]);
  });

  test("an added flow whose title names the issue is evidence, with a digest", () => {
    const flow = { version: 1, title: "Guards #3783", steps: [] };
    const { evidence } = evidenceFor(3783, {
      seeds: [],
      flows: [
        {
          file: "test/consumer-scenarios/flows/x.json",
          contents: JSON.stringify(flow),
        },
      ],
    });
    expect(evidence).toHaveLength(1);
    expect(evidence[0]).toMatchObject({ kind: "flow" });
  });
});

describe("closure commands", () => {
  test("each pinned file runs under fresh seeds from the head commit", () => {
    const { evidence } = evidenceFor(3783, {
      seeds: [
        {
          file: SEEDS,
          before: null,
          after: registry([pin(), pin({ seed: 12 })]),
        },
      ],
      flows: [],
    });
    const commands = closureCommands(evidence, "f".repeat(40), 3);
    expect(commands).toHaveLength(3);
    const seeds = freshSeeds("f".repeat(40), 3783, 3);
    expect(new Set(seeds).size).toBe(3);
    expect(commands[0]).toBe(
      `cd packages/core && PROPERTY_TEST_SEED=${seeds[0]} bun test ./src/ai-edits/law.property.test.ts`,
    );
    expect(freshSeeds("e".repeat(40), 3783, 3)).not.toEqual(seeds);
  });
});
