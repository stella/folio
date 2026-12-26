import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  counterexampleDigest,
  parseReplayCommand,
} from "../test/replay-command";
import {
  closedIssues,
  closureCommands,
  closureTargets,
  digestOfStringified,
  type Evidence,
  evidenceFor,
  freshSeeds,
  uncoveredFingerprints,
} from "./fuzz-closure-check";
import type { ClassState, SeedRow } from "./fuzz-issue-classes";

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

test("a family issue that lists several signatures closes with evidence for each one a pull request pins", () => {
  const other =
    "test/property-seeds/packages%2Fdocx-core%2Fsrc%2Fops%2F__tests__%2Freview.property.test.ts.json";
  const flow = { version: 1, title: "Guards #3783", steps: [] };
  const { evidence, problems } = evidenceFor(3783, {
    seeds: [
      { file: SEEDS, before: null, after: registry([pin()]) },
      {
        file: other,
        before: null,
        after: registry([pin({ seed: 12, path: "1:0" })]),
      },
    ],
    flows: [
      {
        file: "test/consumer-scenarios/flows/x.json",
        contents: JSON.stringify(flow),
      },
    ],
  });
  expect(problems).toEqual([]);
  expect(evidence.map((item) => item.kind)).toEqual(["pin", "pin", "flow"]);
  const commands = closureCommands(evidence, "f".repeat(40), 2, new Map());
  // Every pinned property runs its fresh seeds; the flow replays.
  expect(commands).toHaveLength(5);
  expect(
    commands.filter((command) => command.includes("review.property.test.ts")),
  ).toHaveLength(2);
  expect(
    commands.filter((command) => command.includes("law.property.test.ts")),
  ).toHaveLength(2);
});

test("a reopened family issue closes again only with evidence its new pull request adds", () => {
  // The first fix's pin and flow are in the base: they held nothing, so they prove nothing now.
  const firstFix = registry([pin()]);
  expect(
    evidenceFor(3783, {
      seeds: [{ file: SEEDS, before: firstFix, after: firstFix }],
      flows: [],
    }).evidence,
  ).toEqual([]);
  const refix = evidenceFor(3783, {
    seeds: [
      {
        file: SEEDS,
        before: firstFix,
        after: registry([pin(), pin({ seed: 12, path: "1:0" })]),
      },
    ],
    flows: [],
  });
  expect(refix.problems).toEqual([]);
  expect(
    refix.evidence.map((item) => (item.kind === "pin" ? item.pin.seed : null)),
  ).toEqual([12]);
});

describe("a family issue listing several fingerprints", () => {
  const A = "a".repeat(16);
  const B = "b".repeat(16);
  const C = "c".repeat(16);
  const row = (fingerprint: string, seed: number): SeedRow => ({
    fingerprint,
    flow: "insertText",
    mode: "direct",
    seed,
    path: null,
    repro: `PROPERTY_TEST_SEED=${seed} bun test`,
    replays: [],
    evidence: "",
    firstSeenRun: "run",
  });
  const state = (
    fixed: string[] = [],
  ): Pick<ClassState, "seeds" | "signatures" | "fixed"> => ({
    seeds: [row(A, 101), row(B, 202), row(C, 303)],
    signatures: [A, B, C].map((fingerprint) => ({ fingerprint, lanes: [] })),
    fixed,
  });
  const pinned = (overrides: Record<string, unknown>) =>
    evidenceFor(3783, {
      seeds: [{ file: SEEDS, before: null, after: registry([pin(overrides)]) }],
      flows: [],
    }).evidence;
  const flowNaming = (fingerprint: string): Evidence[] =>
    evidenceFor(3783, {
      seeds: [],
      flows: [
        {
          file: `test/consumer-scenarios/flows/${fingerprint}.json`,
          contents: JSON.stringify({
            version: 1,
            title: `Guards #3783 (${fingerprint})`,
            steps: [],
          }),
        },
      ],
    }).evidence;

  test("evidence for two of three fingerprints leaves the third uncovered", () => {
    const evidence = [
      // A pin replaying A's seed, and one naming B in its note.
      ...pinned({ seed: 101 }),
      ...pinned({ seed: 999, path: "2:0", note: `#3783: ${B} keeps lists` }),
    ];
    expect(evidence).toHaveLength(2);
    expect(uncoveredFingerprints(state(), evidence)).toEqual([C]);
  });

  test("evidence for all three covers the issue", () => {
    const evidence = [
      ...pinned({ seed: 101 }),
      ...pinned({ seed: 999, path: "2:0", note: `#3783: ${B} keeps lists` }),
      ...flowNaming(C),
    ];
    expect(uncoveredFingerprints(state(), evidence)).toEqual([]);
  });

  test("a reopened issue needs evidence only for what its earlier fix did not close", () => {
    const evidence = pinned({ seed: 303 });
    expect(uncoveredFingerprints(state([A, B]), evidence)).toEqual([]);
    expect(uncoveredFingerprints(state([A]), evidence)).toEqual([B]);
  });
});

describe("closure commands", () => {
  const head = "f".repeat(40);
  const propertyEvidence = (properties: Record<string, unknown[]>) =>
    evidenceFor(3783, {
      seeds: [{ file: SEEDS, before: null, after: JSON.stringify(properties) }],
      flows: [],
    }).evidence;
  const source = `
    import { describe, test as spec } from "bun:test";
    import { assertProperty as check } from "../test/property-testing";
    describe("suite", () => {
      spec("author's result [v2]", () => {
        check(property, { id: "a law" });
        check(other, { id: "same test" });
      });
      spec("a different test", () => check(property, { id: "another law" }));
    });
  `;

  test("flow evidence selects the requested replay in the packaged consumer", () => {
    const file = "test/consumer-scenarios/flows/replay.json";
    expect(
      closureCommands(
        [
          {
            kind: "flow",
            issue: 3783,
            file,
            title: "Guards #3783",
            digest: "0123abcd",
          },
        ],
        head,
        3,
        new Map(),
      ),
    ).toEqual([
      `bun scripts/consumer-scenarios.ts --flow '${file}' --only '^replay FOLIO_SCENARIO_FLOW' -- flow-corpus.test.ts`,
    ]);
  });

  test("run each enclosing test once per fresh seed, using the title rather than the registry ID", async () => {
    const evidence = propertyEvidence({
      "a law": [pin(), pin({ seed: 12 })],
      "same test": [pin()],
      "another law": [pin()],
    });
    const reads: string[] = [];
    const targets = await closureTargets(evidence, (file) => {
      reads.push(file);
      return source;
    });
    expect(reads).toEqual(["packages/core/src/ai-edits/law.property.test.ts"]);
    const commands = closureCommands(evidence, head, 3, targets);
    const seeds = freshSeeds(head, 3783, 3);
    expect(new Set(seeds).size).toBe(3);
    expect(commands).toHaveLength(6);
    expect(commands.map(parseReplayCommand)).toEqual(
      [String.raw`author's result \[v2\]$`, "a different test$"].flatMap(
        (pattern) =>
          seeds.map((seed) => ({
            dir: "packages/core",
            file: "src/ai-edits/law.property.test.ts",
            seed,
            path: null,
            factor: 1,
            pattern,
          })),
      ),
    );
    expect(freshSeeds("e".repeat(40), 3783, 3)).not.toEqual(seeds);
  });

  test("a registered property without a provable test title keeps whole-file coverage", async () => {
    const evidence = propertyEvidence({ "a law": [pin()], fallback: [pin()] });
    const targets = await closureTargets(
      evidence,
      () =>
        source +
        `
        function register(spec) {
          spec("not a Bun binding", () => check(property, { id: "fallback" }));
        }
      `,
    );
    expect(targets.size).toBe(1);
    const commands = closureCommands(evidence, head, 1, targets);
    expect(commands).toEqual([
      `cd packages/core && PROPERTY_TEST_SEED=${freshSeeds(head, 3783, 1).at(0)} bun test ./src/ai-edits/law.property.test.ts`,
    ]);
  });

  test("a pin-only property keeps the file's generated fresh-seed runs", async () => {
    const evidence = propertyEvidence({ "a law": [pin()] });
    const targets = await closureTargets(evidence, () =>
      source.replace(
        "assertProperty as check",
        "assertPinnedProperty as check",
      ),
    );
    expect(targets.size).toBe(0);
    expect(closureCommands(evidence, head, 1, targets)[0]).not.toContain("-t");
  });

  test("ambiguous driver bindings keep whole-file coverage", async () => {
    const targets = await closureTargets(
      propertyEvidence({ missing: [pin()], "a law": [pin()] }),
      () => source.replace('id: "same test"', 'id: "a law"'),
    );
    expect(targets.size).toBe(0);
  });
});
