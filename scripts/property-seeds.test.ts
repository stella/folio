import {
  afterAll,
  afterEach,
  beforeEach,
  describe,
  expect,
  setDefaultTimeout,
  spyOn,
  test,
} from "bun:test";
import * as fc from "fast-check";
/**
 * The property-test seed discipline (test/property-testing.ts): per-commit
 * seeds under CI, a replay line on every failure, and the pinned regression
 * seeds in test/property-seeds/ replayed first.
 */
import {
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { commitSeed, hash32 } from "../test/commit-seed";
import { failureMarker } from "../test/consumer-scenarios/support/failure-fingerprints";
import {
  closePropertyDriverAnalysis,
  duplicatePropertyDriverIds,
  propertyDriverAnalyses,
  propertyDriverFiles,
  propertyDriverIds,
  propertyDriverReferenceProblems,
} from "../test/property-driver-ids";
import {
  assertKnownProperty,
  assertPinnedProperty,
  assertProperty,
  enclosingTitles,
  overridePinnedSeedsForTesting,
  PROPERTY_SEEDS_FILE,
  propertyConfig,
  propertyTestTimeout,
  readPinnedSeeds,
  seedFileFor,
  titlePattern,
} from "../test/property-testing";
import { counterexampleDigest } from "../test/replay-command";
import { scanTestTimeout } from "../test/scan-timeout";
import {
  joinPinnedSeeds,
  parseSeedTitles,
  readSeedRegistry,
  splitPinnedSeeds,
  testFileForSeedFile,
} from "../test/seed-registry";
import { runChild, subprocessTestTimeout } from "../test/subprocess";
import { parseFailureRecord } from "./fuzz-failure-issues";

setDefaultTimeout(propertyTestTimeout(5_000));
afterAll(closePropertyDriverAnalysis);

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const registryDriverProblems = async (
  registry: ReturnType<typeof readPinnedSeeds>,
  readSource = (file: string) =>
    readFileSync(path.join(REPO_ROOT, file), "utf8"),
): Promise<string[]> => {
  const problems: string[] = [];
  const fileOf = (key: string) => key.slice(0, key.indexOf("::"));
  const sources = new Map<string, string>();
  for (const key of Object.keys(registry)) {
    const file = fileOf(key);
    if (sources.has(file)) continue;
    try {
      sources.set(file, readSource(file));
    } catch {
      // Reported per entry below.
    }
  }
  const inputs = [...sources].map(([file, text]) => ({ file, text }));
  const analyses = new Map(
    (await propertyDriverAnalyses(inputs)).map((analysis, index) => [
      inputs[index]?.file,
      analysis,
    ]),
  );
  const reported = new Set<string>();
  for (const [key, entries] of Object.entries(registry)) {
    const file = fileOf(key);
    const id = key.slice(key.indexOf("::") + 2);
    const analysis = analyses.get(file);
    if (analysis === undefined) {
      problems.push(`${key}: no such file`);
      continue;
    }
    if (!reported.has(file)) {
      reported.add(file);
      problems.push(
        ...analysis.problems.map((problem) => `${file}::${problem}`),
      );
    }
    if (
      analysis.calls.filter(
        (call) => call.id === id && call.argumentCount === 2,
      ).length !== 1
    ) {
      problems.push(
        `${key}: property ID must select exactly one registry driver`,
      );
    }
    for (const pinned of entries) {
      if (!Number.isInteger(pinned.seed) || (pinned.seed | 0) !== pinned.seed) {
        problems.push(
          `${key}: seed ${String(pinned.seed)} is not a 32-bit integer`,
        );
      }
      if (pinned.path !== undefined && !/^\d+(?::\d+)*$/.test(pinned.path)) {
        problems.push(
          `${key}: path ${JSON.stringify(pinned.path)} is not a fast-check path`,
        );
      }
      if (
        pinned.expectedFailure !== undefined &&
        (!/^T[1-7]$/.test(pinned.expectedFailure.family) ||
          !/^[0-9a-f]{16}$/.test(pinned.expectedFailure.fingerprint))
      ) {
        problems.push(
          `${key}: expectedFailure needs a train family and a normalized fingerprint`,
        );
      }
      if (
        pinned.note.trim() === "" ||
        !/^\d{4}-\d{2}-\d{2}$/.test(pinned.date)
      ) {
        problems.push(`${key}: every entry needs a note and a YYYY-MM-DD date`);
      }
    }
  }
  return problems;
};

const ENV_KEYS = [
  "CI",
  "GITHUB_SHA",
  "PROPERTY_TEST_SEED",
  "PROPERTY_TEST_PATH",
  "PROPERTY_TEST_CASE",
  "PROPERTY_TEST_NUM_RUNS_FACTOR",
  "PROPERTY_TEST_SEED_SALT",
  "FOLIO_FUZZ_HEALTH",
  // Pull request CI reports generated failures; these tests expect them to fail.
  "FOLIO_FUZZ_EXPLORATION",
  "FOLIO_FUZZ_EXPLORATION_DIR",
  "PROPERTY_PIN_DIGESTS",
  "PROPERTY_PINS_ONLY",
] as const;
const savedEnv = Object.fromEntries(
  ENV_KEYS.map((key) => [key, process.env[key]]),
);

afterEach(() => {
  for (const key of ENV_KEYS) {
    const value = savedEnv[key];
    if (value === undefined) Reflect.deleteProperty(process.env, key);
    else process.env[key] = value;
  }
});

beforeEach(() => {
  Reflect.deleteProperty(process.env, "FOLIO_FUZZ_EXPLORATION");
  Reflect.deleteProperty(process.env, "FOLIO_FUZZ_EXPLORATION_DIR");
});

const withEnv = (
  env: Partial<Record<(typeof ENV_KEYS)[number], string>>,
): void => {
  for (const key of ENV_KEYS) Reflect.deleteProperty(process.env, key);
  Object.assign(process.env, env);
};

/** Two sites on different lines, so each gets its own seed. */
const seedAtFirstSite = (): number | undefined => propertyConfig().seed;
const seedAtSecondSite = (): number | undefined => propertyConfig().seed;

describe("per-commit seeds", () => {
  test("under CI a property's seed follows the commit, its call site and the factor", () => {
    withEnv({ CI: "true", GITHUB_SHA: "a".repeat(40) });
    const first = seedAtFirstSite();
    expect(first).toBeNumber();
    expect(seedAtFirstSite()).toBe(first);
    expect(seedAtSecondSite()).not.toBe(first);
    expect(commitSeed("salt")).toBe(commitSeed("salt"));

    process.env["PROPERTY_TEST_NUM_RUNS_FACTOR"] = "5";
    expect(seedAtFirstSite()).not.toBe(first);
  });

  test("locally fast-check picks the seed; PROPERTY_TEST_SEED pins it everywhere", () => {
    withEnv({});
    expect(seedAtFirstSite()).toBeUndefined();
    withEnv({ CI: "true", PROPERTY_TEST_SEED: "42" });
    expect(seedAtFirstSite()).toBe(42);
    expect(propertyConfig({ seed: 7 }).seed).toBe(7);
  });

  test("the hash spreads one-character salts apart", () => {
    const seeds = new Set(
      Array.from({ length: 1000 }, (_, index) => hash32(`s${String(index)}`)),
    );
    expect(seeds.size).toBe(1000);
    expect([...seeds].every((seed) => (seed | 0) === seed)).toBe(true);
  });

  test("PROPERTY_TEST_PATH applies only under the seed it was found with", () => {
    withEnv({ PROPERTY_TEST_SEED: "9", PROPERTY_TEST_PATH: "3:1" });
    expect(propertyConfig().path).toBe("3:1");
    expect(propertyConfig({ seed: 8 }).path).toBeUndefined();
  });
});

describe("failure reporting", () => {
  // `tail` runs after the read; the check's own test uses it to break it.
  const readRegistryWithNode = (
    module: string,
    tail = "",
    hangTimeoutMs?: number,
  ) =>
    runChild(
      [
        "node",
        "--experimental-strip-types",
        "--input-type=module",
        "-e",
        `import { readSeedRegistry } from ${JSON.stringify(module)};
process.stdout.write(JSON.stringify(Object.keys(readSeedRegistry()).length));${tail}`,
      ],
      { cwd: REPO_ROOT, hangTimeoutMs },
    );

  test(
    "Node runners import and read the default seed registry",
    () => {
      const outcome = readRegistryWithNode("./test/seed-registry.ts");
      expect(outcome).toMatchObject({ kind: "exited", exitCode: 0 });
      expect(Number(outcome.stdout)).toBeGreaterThan(0);
    },
    subprocessTestTimeout(),
  );

  test(
    "the Node registry check reports a missing module and a reader that never exits",
    () => {
      expect(
        readRegistryWithNode("./test/no-such-seed-registry.ts"),
      ).toMatchObject({ kind: "exited", exitCode: 1, stdout: "" });
      // A child that never exits is hung however fast the runner is, so a short
      // guard proves the report without depending on runner speed.
      const hung = readRegistryWithNode(
        "./test/seed-registry.ts",
        "\nsetInterval(() => {}, 1_000);",
        scanTestTimeout(1_000),
      );
      expect(hung).toMatchObject({ kind: "hung" });
      expect(Number(hung.stdout)).toBeGreaterThan(0);
    },
    subprocessTestTimeout(2),
  );

  test(
    "explicit nightly fuzz files execute and report their own replay source",
    () => {
      const directory = mkdtempSync(
        path.join(REPO_ROOT, "test/.property-replay-"),
      );
      const fixture = path.join(directory, "fixture.fuzz.ts");
      writeFileSync(
        fixture,
        `import { test } from "bun:test";
import * as fc from "fast-check";
import { assertProperty } from "../property-testing";
test("nightly replay fixture", async () => {
  await assertProperty(fc.property(fc.constant(false), (value) => value), { seed: 33, numRuns: 2, examples: [[true]], id: "nightly replay fixture" });
});
`,
      );
      try {
        const result = runChild([process.execPath, "test", fixture], {
          cwd: REPO_ROOT,
          env: {
            ...process.env,
            CI: "true",
            PROPERTY_TEST_SEED: "33",
            PROPERTY_TEST_NUM_RUNS_FACTOR: "1",
            PROPERTY_TEST_PATH: "",
            FOLIO_PROPERTY_FAILURES_DIR: path.join(directory, "records"),
          },
        });
        expect(result).toMatchObject({ kind: "exited", exitCode: 1 });
        const output = result.stderr + result.stdout;
        const relative = path.relative(REPO_ROOT, fixture);
        expect(output).toContain(`bun test ./${relative}`);
        expect(output).toContain(`"file":"${relative}"`);
        expect(output).toContain(`${relative}::nightly replay fixture`);
        expect(output).not.toContain("did not match any test files");
        const files = readdirSync(path.join(directory, "records"));
        const recordFiles = files.filter(
          (file) => !file.endsWith(".flow.json"),
        );
        expect(recordFiles).toHaveLength(1);
        expect(
          files.filter((file) => file.endsWith(".flow.json")),
        ).toHaveLength(1);
        const file = recordFiles.at(0);
        if (!file) throw new Error("Missing failure record");
        const persisted = parseFailureRecord(
          JSON.parse(
            readFileSync(path.join(directory, "records", file), "utf8"),
          ),
        );
        expect(persisted?.marker.seed).toBe(33);
        expect(persisted?.marker.path).toBe("1");
        expect(persisted?.marker.pin).toEqual({
          path: "0",
          digest: counterexampleDigest([false]),
        });
        expect(persisted?.marker.test).toBe(
          `${relative}::nightly replay fixture`,
        );
        expect(persisted?.flow).toEqual([false]);
        expect(persisted?.replays.at(0)).toContain(`bun test ./${relative}`);
        expect(persisted?.error).not.toBe("undefined");
      } finally {
        rmSync(directory, { recursive: true, force: true });
      }
    },
    subprocessTestTimeout(),
  );

  test("a failure names the seed, the path and a replay line for this test", async () => {
    withEnv({});
    let message = "";
    try {
      await fc.assert(
        fc.property(fc.nat(), (value) => value < 50),
        propertyConfig({ seed: 1234, numRuns: 200 }),
      );
    } catch (error) {
      message = (error as Error).message;
    }
    expect(message).toContain("seed: 1234");
    const replay = message
      .split("\n")
      .find((line) => line.startsWith("Replay: "));
    expect(replay).toMatch(
      /^Replay: PROPERTY_TEST_SEED=1234 PROPERTY_TEST_PATH='[\d:]+' PROPERTY_TEST_CASE=[0-9a-f]{8} bun test \.\/scripts\/property-seeds\.test\.ts -t 'a failure names the seed, the path and a replay line for this test'$/,
    );
    expect(message).toContain(
      `under "a failure names the seed, the path and a replay line for this test" in ${seedFileFor("scripts/property-seeds.test.ts")}`,
    );
  });

  test("a pin printed for a property with examples replays its counterexample", async () => {
    withEnv({});
    const failing = async (): Promise<string> => {
      try {
        await assertProperty(
          fc.property(fc.nat(), (value) => value < 50),
          {
            id: "pin past examples",
            seed: 1234,
            numRuns: 200,
            examples: [[1], [2], [3]],
          },
        );
      } catch (error) {
        return (error as Error).message;
      }
      return "";
    };
    const first = await failing();
    const pin = /Pin: add (\{.*?\}) \(with a note/.exec(first)?.[1];
    const entry = JSON.parse(pin as string) as {
      seed: number;
      path: string;
      digest: string;
      counterexample: string;
    };
    // The suggested pin names its counterexample by digest and by value.
    expect(entry.digest).toMatch(/^[0-9a-f]{8}$/u);
    expect(entry.counterexample).toBe(
      /Counterexample: (.*)/.exec(first)?.[1] as string,
    );
    expect(entry.path).not.toBe(
      /PROPERTY_TEST_PATH='([\d:]+)'/.exec(first)?.[1] as string,
    );
    overridePinnedSeedsForTesting({
      "scripts/property-seeds.test.ts::pin past examples": [
        { ...entry, note: "test", date: "2026-11-05" },
      ],
    });
    const replayed = await failing();
    overridePinnedSeedsForTesting(undefined);
    expect(replayed).toContain("Pinned regression seed 1234");
    expect(/Counterexample: (.*)/.exec(replayed)?.[1]).toBe(
      /Counterexample: (.*)/.exec(first)?.[1] as string,
    );
  });

  test("a failing example prints a replay line and no pin", async () => {
    withEnv({});
    let message = "";
    try {
      await assertProperty(
        fc.property(fc.nat(), (value) => value !== 1_000_003),
        { id: "failing example", numRuns: 1, examples: [[1_000_003]] },
      );
    } catch (error) {
      message = (error as Error).message;
    }
    expect(message).toContain("Replay: ");
    expect(message).not.toContain("Pin: add");
  });

  test("the replay line replays the failure", async () => {
    withEnv({});
    const failing = async (): Promise<string> => {
      try {
        await fc.assert(
          fc.property(fc.array(fc.nat()), (values) => values.length < 3),
          propertyConfig({ numRuns: 200 }),
        );
      } catch (error) {
        return (error as Error).message;
      }
      return "";
    };
    const first = await failing();
    const seed = /PROPERTY_TEST_SEED=(-?\d+)/.exec(first)?.[1];
    const shrunkPath = /PROPERTY_TEST_PATH='([\d:]+)'/.exec(first)?.[1];
    expect(seed).toBeDefined();
    withEnv({
      PROPERTY_TEST_SEED: seed as string,
      PROPERTY_TEST_PATH: shrunkPath as string,
    });
    const replayed = await failing();
    expect(/Counterexample: (.*)/.exec(replayed)?.[1]).toBe(
      /Counterexample: (.*)/.exec(first)?.[1] as string,
    );
  });

  describe("a replay of the case the replay line names", () => {
    const record = async (): Promise<{
      seed: string;
      path: string;
      digest: string;
      counterexample: string;
    }> => {
      withEnv({});
      let message = "";
      try {
        await fc.assert(
          fc.property(fc.array(fc.nat()), (values) => values.length < 3),
          propertyConfig({ numRuns: 200 }),
        );
      } catch (error) {
        message = (error as Error).message;
      }
      const replay = /Replay: (.*)/.exec(message)?.[1] ?? "";
      return {
        seed: /PROPERTY_TEST_SEED=(-?\d+)/.exec(replay)?.[1] ?? "",
        path: /PROPERTY_TEST_PATH='([\d:]+)'/.exec(replay)?.[1] ?? "",
        digest: /PROPERTY_TEST_CASE=([0-9a-f]{8})/.exec(replay)?.[1] ?? "",
        counterexample: /Counterexample: (.*)/.exec(message)?.[1] ?? "",
      };
    };
    const outcome = async (
      arbitrary: fc.Arbitrary<number[]>,
      holds: (values: number[]) => boolean,
    ): Promise<string> => {
      try {
        await fc.assert(
          fc.property(arbitrary, holds),
          propertyConfig({ numRuns: 200 }),
        );
      } catch (error) {
        return (error as Error).message;
      }
      return "passed";
    };

    test("reproduces the recorded counterexample when its path still leads there", async () => {
      const recorded = await record();
      expect(recorded.digest).not.toBe("");
      withEnv({
        PROPERTY_TEST_SEED: recorded.seed,
        PROPERTY_TEST_PATH: recorded.path,
        PROPERTY_TEST_CASE: recorded.digest,
      });
      const replayed = await outcome(
        fc.array(fc.nat()),
        (values) => values.length < 3,
      );
      expect(/Counterexample: (.*)/.exec(replayed)?.[1]).toBe(
        recorded.counterexample,
      );
    });

    test("fails as stale when the path leads elsewhere, even to a passing case", async () => {
      const recorded = await record();
      withEnv({
        PROPERTY_TEST_SEED: recorded.seed,
        PROPERTY_TEST_PATH: recorded.path,
        PROPERTY_TEST_CASE: recorded.digest,
      });
      // Another generator: the path now names some other case, which passes.
      expect(
        await outcome(
          fc.array(fc.nat()).map((values) => values.map((value) => value + 1)),
          () => true,
        ),
      ).toContain("Stale replay");
    });

    test("does not replay the property's pinned seeds first", async () => {
      withEnv({});
      const pinnedSeed = 101;
      const [poisoned] = await fc.sample(fc.integer(), {
        seed: pinnedSeed,
        numRuns: 1,
      });
      overridePinnedSeedsForTesting({
        "scripts/property-seeds.test.ts::named case skips pins": [
          { seed: pinnedSeed, note: "test", date: "2026-11-20" },
        ],
      });
      const run = () =>
        assertProperty(
          fc.property(fc.integer(), (value) => value !== poisoned),
          { id: "named case skips pins", numRuns: 1 },
        );
      // The pinned seed's first case fails, so a run that replays it throws.
      expect(run).toThrow("Pinned regression seed 101");
      // The named case passes, and the pin is not replayed before it.
      withEnv({ PROPERTY_TEST_SEED: "5", PROPERTY_TEST_PATH: "0" });
      expect(run).not.toThrow();
      overridePinnedSeedsForTesting(undefined);
    });
  });

  test("under CI a failure also logs one machine-readable line", async () => {
    withEnv({ CI: "true", GITHUB_SHA: "c".repeat(40) });
    const logged: string[] = [];
    const original = console.error;
    console.error = (...parts: unknown[]) => {
      logged.push(parts.join(" "));
    };
    try {
      await expect(
        fc.assert(
          fc.property(fc.nat(), (value) => value < 10),
          propertyConfig({ numRuns: 200 }),
        ),
      ).rejects.toThrow();
    } finally {
      console.error = original;
    }
    const line = logged.find((entry) => entry.startsWith("PROPERTY_FAILURE "));
    const report = JSON.parse(
      (line as string).slice("PROPERTY_FAILURE ".length),
    ) as Record<string, unknown>;
    expect(report).toMatchObject({
      file: "scripts/property-seeds.test.ts",
      test: "under CI a failure also logs one machine-readable line",
      counterexample: "[10]",
      pinned: false,
    });
    expect(report["seed"]).toBeNumber();
    const markerLines = logged.filter((entry) =>
      entry.startsWith("FOLIO_FAILURE "),
    );
    expect(markerLines).toHaveLength(1);
    const markerLine = markerLines[0];
    const marker = JSON.parse(
      (markerLine as string).slice("FOLIO_FAILURE ".length),
    ) as Record<string, unknown>;
    expect(marker).toMatchObject({
      test: "scripts/property-seeds.test.ts::under CI a failure also logs one machine-readable line",
      assertion: "Property failed by returning false",
    });
    expect(marker["seed"]).toBe(report["seed"]);
    expect(marker["repro"]).toBe(report["replay"]);
  });
});

describe("pinned regression seeds", () => {
  const FILE = "scripts/property-seeds.test.ts";
  const entry = (seed: number) => ({ seed, note: "test", date: "2026-09-27" });
  afterEach(() => {
    overridePinnedSeedsForTesting(undefined);
  });

  describe("counterexample digests", () => {
    const ID = "digested pin";
    // A property's case is the tuple of its arguments.
    const firstCase = async (seed: number): Promise<number> =>
      (await fc.sample(fc.integer(), { seed, numRuns: 1 }))[0] ?? 0;
    const pin = (digest: string) => ({
      ...entry(303),
      path: "0",
      digest,
    });
    const run = (seen: number[] = []) =>
      assertProperty(
        fc.property(fc.integer(), (value) => {
          seen.push(value);
        }),
        { id: "digested pin", seed: 5, numRuns: 2 },
      );

    test("a pin whose path reaches its counterexample replays it", async () => {
      withEnv({});
      overridePinnedSeedsForTesting({
        [`${FILE}::${ID}`]: [pin(counterexampleDigest([await firstCase(303)]))],
      });
      const seen: number[] = [];
      await run(seen);
      expect(seen.at(0)).toBe(await firstCase(303));
    });

    test("a pin whose path reaches another case fails as stale, even when it passes", async () => {
      withEnv({});
      overridePinnedSeedsForTesting({ [`${FILE}::${ID}`]: [pin("00000000")] });
      await expect(async () => run()).rejects.toThrow(
        "Stale pin: seed 303 path 0",
      );
    });

    test("a recording run writes the digest it reached instead of checking it", async () => {
      const dir = mkdtempSync(path.join(tmpdir(), "pin-digests-"));
      const file = path.join(dir, "digests.jsonl");
      try {
        withEnv({ PROPERTY_PIN_DIGESTS: file, PROPERTY_PINS_ONLY: "1" });
        overridePinnedSeedsForTesting({
          [`${FILE}::${ID}`]: [pin("00000000"), entry(404)],
        });
        const seen: number[] = [];
        await run(seen);
        // Pins only: the pin with a path, then the pathless pin's run, no generated pass.
        expect(seen).toEqual([
          await firstCase(303),
          ...(await fc.sample(fc.integer(), { seed: 404, numRuns: 2 })),
        ]);
        expect(
          readFileSync(file, "utf8")
            .trim()
            .split("\n")
            .map((line) => JSON.parse(line) as unknown),
        ).toEqual([
          {
            key: `${FILE}::${ID}`,
            seed: 303,
            path: "0",
            digest: counterexampleDigest([await firstCase(303)]),
          },
        ]);
      } finally {
        rmSync(dir, { recursive: true, force: true });
      }
    });

    test("the registry refuses digests without a path and removal notes with one", () => {
      const parse = (pins: unknown[]) => () =>
        parseSeedTitles(JSON.stringify({ title: pins }), "pins.json");
      const base = { seed: 1, note: "n", date: "2026-11-29" };
      expect(
        parse([{ ...base, path: "1:2", digest: "0a1b2c3d" }]),
      ).not.toThrow();
      expect(parse([{ ...base, digest: "0a1b2c3d" }])).toThrow();
      expect(parse([{ ...base, path: "1", digest: "xyz" }])).toThrow();
      expect(parse([{ ...base, removal: "no recorded path" }])).not.toThrow();
      expect(parse([{ ...base, path: "1", removal: "no" }])).toThrow();
      expect(
        parse([
          { ...base, path: "1", digest: "0a1b2c3d", counterexample: "[1]" },
        ]),
      ).not.toThrow();
      expect(parse([{ ...base, path: "1", counterexample: "[1]" }])).toThrow();
    });
  });

  describe("nested presentation", () => {
    test("a display rename keeps the logical property pin", async () => {
      withEnv({});
      overridePinnedSeedsForTesting({
        [`${FILE}::stable nested property`]: [entry(101)],
      });
      const seen: number[] = [];
      await assertProperty(
        fc.property(fc.integer(), (value) => {
          seen.push(value);
        }),
        { id: "stable nested property", seed: 5, numRuns: 2 },
      );
      expect(seen).toEqual([
        ...(await fc.sample(fc.integer(), { seed: 101, numRuns: 2 })),
        ...(await fc.sample(fc.integer(), { seed: 5, numRuns: 2 })),
      ]);
    });
  });

  test("replay the pinned seeds before the generated runs", async () => {
    withEnv({});
    const pinned = [entry(101), entry(202)];
    overridePinnedSeedsForTesting({
      [`${FILE}::replay the pinned seeds before the generated runs`]: pinned,
    });
    const seen: number[] = [];
    const drawnBy = (seed: number): Promise<number[]> =>
      fc.sample(fc.integer({ min: 0, max: 1_000_000 }), { seed, numRuns: 3 });
    await assertProperty(
      fc.property(fc.integer({ min: 0, max: 1_000_000 }), (value) => {
        seen.push(value);
      }),
      {
        numRuns: 3,
        seed: 5,
        id: "replay the pinned seeds before the generated runs",
      },
    );
    expect(seen).toEqual([
      ...(await drawnBy(101)),
      ...(await drawnBy(202)),
      ...(await drawnBy(5)),
    ]);
  });

  test("replay the pinned seeds for an async property too", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({
      [`${FILE}::replay the pinned seeds for an async property too`]: [
        entry(1),
      ],
    });
    let runs = 0;
    await assertProperty(
      fc.property(fc.nat(), async () => {
        runs += 1;
      }),
      {
        numRuns: 2,
        seed: 5,
        id: "replay the pinned seeds for an async property too",
      },
    );
    expect(runs).toBe(2 * 2);
  });

  test("a pinned replay rejects when its raw property run completes zero cases", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({
      [`${FILE}::a pinned replay rejects when its raw property run completes zero cases`]:
        [{ ...entry(101), path: "0:1" }],
    });
    let cases = 0;
    await expect(async () =>
      assertProperty(
        fc.property(fc.constant(1), () => {
          cases += 1;
          return true;
        }),
        {
          seed: 202,
          numRuns: 1,
          id: "a pinned replay rejects when its raw property run completes zero cases",
        },
      ),
    ).rejects.toThrow(
      /Fuzz infrastructure: Fuzz run interrupted or executed zero cases/,
    );
    expect(cases).toBe(0);
  });

  test("a generated pass rejects when its raw property run completes zero cases", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({});
    let cases = 0;
    await expect(async () =>
      assertProperty(
        fc.property(fc.constant(1), () => {
          cases += 1;
          return true;
        }),
        {
          seed: 202,
          path: "0:1",
          numRuns: 1,
          id: "a generated pass rejects when its raw property run completes zero cases",
        },
      ),
    ).rejects.toThrow(
      /Fuzz infrastructure: Fuzz run interrupted or executed zero cases/,
    );
    expect(cases).toBe(0);
  });

  test("a pinned case deeper than one step that passes runs once, not its shrink siblings", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({
      [`${FILE}::a deep pinned case that passes runs once`]: [
        { ...entry(101), path: "0:0" },
      ],
      [`${FILE}::a deep async pinned case that passes runs once`]: [
        { ...entry(101), path: "0:0" },
      ],
    });
    const arbitrary = fc.integer({ min: 1_000, max: 1_000_000 });
    let runs = 0;
    await assertProperty(
      fc.property(arbitrary, () => {
        runs += 1;
      }),
      {
        seed: 5,
        numRuns: 1,
        id: "a deep pinned case that passes runs once",
      },
    );
    // One pinned case and one generated case.
    expect(runs).toBe(2);
    let asyncRuns = 0;
    await assertProperty(
      fc.property(arbitrary, async () => {
        asyncRuns += 1;
      }),
      {
        seed: 5,
        numRuns: 1,
        id: "a deep async pinned case that passes runs once",
      },
    );
    expect(asyncRuns).toBe(2);
  });

  test("a replay deeper than one step still shrinks the case it finds failing", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({});
    await expect(async () =>
      assertProperty(
        // The path's case is the second shrink of the first draw, about half of it.
        fc.property(fc.integer({ min: 0, max: 1_000_000 }), (value) => {
          if (value > 100) throw new Error("too large");
        }),
        {
          seed: 101,
          path: "0:1",
          numRuns: 1,
          id: "a replay deeper than one step still shrinks the case it finds failing",
        },
      ),
    ).rejects.toThrow(/Counterexample: \[101\]/);
  });

  test("pinned-only assertions never draw a fresh pass or scale its case count", async () => {
    withEnv({ PROPERTY_TEST_NUM_RUNS_FACTOR: "3" });
    const pinned = [entry(101), entry(202)];
    overridePinnedSeedsForTesting({
      [`${FILE}::pinned-only assertions never draw a fresh pass or scale its case count`]:
        pinned,
    });
    let runs = 0;
    await assertPinnedProperty(
      fc.property(fc.nat(), () => {
        runs += 1;
      }),
      {
        numRuns: 200,
        id: "pinned-only assertions never draw a fresh pass or scale its case count",
      },
    );
    expect(runs).toBe(pinned.length);
  });

  test("pinned-only assertions fail when no fixed seed is registered", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({});
    await expect(async () =>
      assertPinnedProperty(
        fc.property(fc.nat(), () => true),
        { id: "pinned-only assertions fail when no fixed seed is registered" },
      ),
    ).rejects.toThrow(/No fixed regression seeds/);
  });

  test("fuzz health brackets pinned and generated runs", async () => {
    withEnv({ FOLIO_FUZZ_HEALTH: "1" });
    const pinned = [entry(101), entry(202)];
    overridePinnedSeedsForTesting({
      [`${FILE}::fuzz health brackets pinned and generated runs`]: pinned,
      [`${FILE}::fuzz health brackets async pinned and generated runs`]: pinned,
    });
    const logged: string[] = [];
    const logger = spyOn(console, "log").mockImplementation((line: unknown) => {
      logged.push(String(line));
    });
    try {
      await assertProperty(
        fc.property(fc.constant(1), () => true),
        { numRuns: 1, id: "fuzz health brackets pinned and generated runs" },
      );
      await assertProperty(
        fc.property(fc.constant(1), async () => true),
        {
          numRuns: 1,
          id: "fuzz health brackets async pinned and generated runs",
        },
      );
    } finally {
      logger.mockRestore();
    }
    const statuses = logged.map(
      (line) => JSON.parse(line.slice("FOLIO_FUZZ_HEALTH ".length)).status,
    );
    const oneRun = ["started", "passed"];
    const oneAssertion = [...pinned.flatMap(() => oneRun), ...oneRun];
    expect(statuses).toEqual([...oneAssertion, ...oneAssertion]);
  });

  test("explicit examples do not shift a pinned replay path", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({
      [`${FILE}::explicit examples do not shift a pinned replay path`]: [
        { ...entry(101), path: "0" },
      ],
    });
    const seen: number[] = [];
    await assertProperty(
      fc.property(fc.nat({ max: 10 }), (value) => {
        seen.push(value);
      }),
      {
        numRuns: 2,
        seed: 5,
        examples: [[99]],
        id: "explicit examples do not shift a pinned replay path",
      },
    );
    expect(seen.at(0)).toBe(
      (await fc.sample(fc.nat({ max: 10 }), { seed: 101, numRuns: 1 })).at(0),
    );
    expect(seen).toContain(99);
  });

  test("refuse a property with pinned seeds that bypasses assertProperty", () => {
    withEnv({});
    overridePinnedSeedsForTesting({
      [`${FILE}::refuse a property with pinned seeds that bypasses assertProperty`]:
        [entry(1)],
    });
    expect(() => propertyConfig()).toThrow(
      /only replay through assertProperty/,
    );
  });

  const recordedFailure = (title: string, failure: unknown) => ({
    family: "T1",
    fingerprint: failureMarker({
      test: `${FILE}::${title}`,
      seed: 101,
      repro: "",
      failure,
    }).fingerprint,
  });

  test("expected seed fails if its bug is fixed", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({
      [`${FILE}::expected seed fails if its bug is fixed`]: [
        {
          ...entry(101),
          expectedFailure: recordedFailure(
            "expected seed fails if its bug is fixed",
            new Error("known bug"),
          ),
        },
      ],
    });
    await expect(async () =>
      assertProperty(
        fc.property(fc.nat(), () => true),
        { id: "expected seed fails if its bug is fixed" },
      ),
    ).rejects.toThrow(/remove expectedFailure/);
  });

  test("expected seed accepts only its recorded fingerprint", async () => {
    withEnv({});
    overridePinnedSeedsForTesting({
      [`${FILE}::expected seed accepts only its recorded fingerprint`]: [
        {
          ...entry(101),
          expectedFailure: recordedFailure(
            "expected seed accepts only its recorded fingerprint",
            new Error("known bug"),
          ),
        },
      ],
    });
    await expect(async () =>
      assertProperty(
        fc.property(fc.nat(), () => {
          throw new Error("different bug");
        }),
        { id: "expected seed accepts only its recorded fingerprint" },
      ),
    ).rejects.toThrow(/different bug/);
  });

  test("matching expected seed runs once and the generated pass stays independent", async () => {
    withEnv({ PROPERTY_TEST_NUM_RUNS_FACTOR: "3" });
    const title =
      "matching expected seed runs once and the generated pass stays independent";
    const arb = fc.nat();
    const replayValue = (await fc.sample(arb, { seed: 101, numRuns: 1 })).at(0);
    overridePinnedSeedsForTesting({
      [`${FILE}::${title}`]: [
        {
          ...entry(101),
          expectedFailure: recordedFailure(title, new Error("known bug")),
        },
      ],
    });
    let replays = 0;
    let generated = 0;
    await assertProperty(
      fc.property(arb, (value) => {
        if (value === replayValue) {
          replays += 1;
          throw new Error("known bug");
        }
        generated += 1;
      }),
      {
        seed: 5,
        numRuns: 2,
        examples: [[-1]],
        reporter: () => {},
        id: "matching expected seed runs once and the generated pass stays independent",
      },
    );
    expect(replays).toBe(1);
    expect(generated).toBe(6);
  });

  test("expected seed does not excuse a failing generated pass", async () => {
    withEnv({});
    const title = "expected seed does not excuse a failing generated pass";
    overridePinnedSeedsForTesting({
      [`${FILE}::${title}`]: [
        {
          ...entry(101),
          expectedFailure: recordedFailure(title, new Error("known bug")),
        },
      ],
    });
    await expect(async () =>
      assertProperty(
        fc.property(fc.constant(1), () => {
          throw new Error("known bug");
        }),
        {
          seed: 5,
          numRuns: 1,
          id: "expected seed does not excuse a failing generated pass",
        },
      ),
    ).rejects.toThrow(/Property failed/);
  });

  test("async expected seed cannot bypass its ratchet with a reporter", async () => {
    withEnv({});
    const title =
      "async expected seed cannot bypass its ratchet with a reporter";
    overridePinnedSeedsForTesting({
      [`${FILE}::${title}`]: [
        {
          ...entry(101),
          expectedFailure: recordedFailure(title, new Error("known bug")),
        },
      ],
    });
    await expect(
      assertProperty(
        fc.property(fc.nat(), async () => true),
        {
          reporter: async () => {},
          id: "async expected seed cannot bypass its ratchet with a reporter",
        },
      ),
    ).rejects.toThrow(/remove expectedFailure/);
  });

  test("known kind fails when one recorded cause is fixed", async () => {
    withEnv({});
    const title = "known kind fails when one recorded cause is fixed";
    const bug = new Error("first cause");
    await expect(async () =>
      assertKnownProperty(
        fc.property(fc.constant(1), () => {
          throw bug;
        }),
        {
          numRuns: 2,
          expectedFailures: [
            recordedFailure(title, bug),
            recordedFailure(title, new Error("fixed cause")),
          ],
          id: "known kind fails when one recorded cause is fixed",
        },
      ),
    ).rejects.toThrow(/fixed: set this kind to holds/);
  });

  test("known kind requires witnesses for every cause and propagates new failures", async () => {
    withEnv({});
    const title =
      "known kind requires witnesses for every cause and propagates new failures";
    const first = new Error("first cause");
    const second = new Error("second cause");
    const expected = [
      recordedFailure(title, first),
      recordedFailure(title, second),
    ];
    await assertKnownProperty(
      fc.property(fc.integer(), (value) => {
        throw value === 1 ? first : second;
      }),
      {
        numRuns: 2,
        examples: [[1], [2]],
        expectedFailures: expected,
        id: "known kind requires witnesses for every cause and propagates new failures",
      },
    );
    await expect(async () =>
      assertKnownProperty(
        fc.property(fc.constant(1), () => {
          throw new Error("unexpected cause");
        }),
        {
          numRuns: 1,
          reporter: () => {},
          expectedFailures: expected,
          id: "known kind propagates unexpected failures",
        },
      ),
    ).rejects.toThrow(/Property failed/);
  });

  test("known fingerprint assigned to another kind cannot suppress its failure", async () => {
    withEnv({});
    const title =
      "known fingerprint assigned to another kind cannot suppress its failure";
    const bug = new Error("shared symptom");
    await expect(async () =>
      assertKnownProperty(
        fc.property(fc.constantFrom("holds", "known"), () => {
          throw bug;
        }),
        {
          numRuns: 1,
          examples: [["holds"]],
          expectedFailures: [
            {
              ...recordedFailure(title, bug),
              matches: ([kind]) => kind === "known",
            },
          ],
          id: "known fingerprint assigned to another kind cannot suppress its failure",
        },
      ),
    ).rejects.toThrow(/Property failed/);
  });

  test("shared fingerprint requires a witness for each declared owner", async () => {
    withEnv({});
    const title =
      "shared fingerprint requires a witness for each declared owner";
    const bug = new Error("shared symptom");
    await expect(async () =>
      assertKnownProperty(
        fc.property(fc.constantFrom("first", "second"), () => {
          throw bug;
        }),
        {
          numRuns: 1,
          examples: [["first"]],
          expectedFailures: [
            {
              ...recordedFailure(title, bug),
              matches: ([kind]) => kind === "first",
            },
            {
              ...recordedFailure(title, bug),
              matches: ([kind]) => kind === "second",
            },
          ],
          id: "shared fingerprint requires a witness for each declared owner",
        },
      ),
    ).rejects.toThrow(/fixed: set this kind to holds/);
    await assertKnownProperty(
      fc.property(fc.constantFrom("first", "second"), () => {
        throw bug;
      }),
      {
        numRuns: 2,
        examples: [["first"], ["second"]],
        expectedFailures: [
          {
            ...recordedFailure(
              "shared fingerprint sees every declared owner",
              bug,
            ),
            matches: ([kind]) => kind === "first",
          },
          {
            ...recordedFailure(
              "shared fingerprint sees every declared owner",
              bug,
            ),
            matches: ([kind]) => kind === "second",
          },
        ],
        id: "shared fingerprint sees every declared owner",
      },
    );
  });

  test("async known property executes hooks and requires a generated witness", async () => {
    withEnv({});
    const title =
      "async known property executes hooks and requires a generated witness";
    let before = 0;
    let after = 0;
    const bug = new Error("known bug");
    await assertKnownProperty(
      fc.property(fc.constant(1), async () => {
        throw bug;
      }),
      {
        plugins: [
          fc.beforeEach(() => {
            before += 1;
          }),
          fc.afterEach(() => {
            after += 1;
          }),
        ],
        numRuns: 2,
        expectedFailures: [recordedFailure(title, bug)],
        id: "async known property executes hooks and requires a generated witness",
      },
    );
    expect(before).toBe(2);
    expect(after).toBe(2);
  });

  test(
    `every ${PROPERTY_SEEDS_FILE} entry names a test that asserts through a registry driver`,
    async () => {
      expect(await registryDriverProblems(readPinnedSeeds())).toEqual([]);
    },
    propertyTestTimeout(30_000),
  );

  test("property-driver discovery includes source roots and excludes generated or compile-only files", () => {
    const files = {
      "packages/example/src/nested/property.test.ts": "included",
      "scripts/check.test.ts": "included",
      "test/driver.fuzz.ts": "included",
      "tests/adapter/property.test.tsx": "included",
      "packages/example/src/no-import.test.ts": "unrelated",
      "scripts/check.test.js": "excluded",
      "packages/example/typecheck/property.typecheck.ts": "excluded",
      "packages/example/node_modules/dependency/property.test.ts": "excluded",
      "packages/example/dist/property.test.ts": "excluded",
      "test/.generated/property.test.ts": "excluded",
      "tests/coverage/property.test.ts": "excluded",
      "tests/visual/fixtures/parity-tmp-example/property.test.ts": "excluded",
    } as const;
    const root = mkdtempSync(path.join(tmpdir(), "folio-property-source-"));
    try {
      for (const [file, selection] of Object.entries(files)) {
        const absolute = path.join(root, file);
        mkdirSync(path.dirname(absolute), { recursive: true });
        writeFileSync(
          absolute,
          selection === "unrelated"
            ? "export const unrelated = true;"
            : 'import { assertProperty } from "../property-testing";',
        );
      }
      expect(propertyDriverFiles(root)).toEqual(
        Object.entries(files)
          .filter(([, selection]) => selection === "included")
          .map(([file]) => file)
          .toSorted(),
      );
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });

  test(
    "every imported property driver declares a literal ID in its options",
    async () => {
      // Verify discovery works without executables on PATH.
      const previousPath = process.env["PATH"];
      process.env["PATH"] = "";
      try {
        const files = propertyDriverFiles(REPO_ROOT);
        const analyses = await propertyDriverAnalyses(
          files.map((file) => ({
            text: readFileSync(path.join(REPO_ROOT, file), "utf8"),
            file,
          })),
        );
        const calls = files.flatMap((file, index) => {
          const analysis = analyses[index] ?? { calls: [], problems: [] };
          expect(analysis.problems).toEqual([]);
          expect(duplicatePropertyDriverIds(analysis.calls)).toEqual([]);
          return analysis.calls.map(({ id, argumentCount }) => ({
            file,
            id,
            argumentCount,
          }));
        });
        expect(calls.length).toBeGreaterThan(0);
        expect(
          calls.filter(
            ({ id, argumentCount }) => !id?.trim() || argumentCount !== 2,
          ),
        ).toEqual([]);
      } finally {
        if (previousPath === undefined)
          Reflect.deleteProperty(process.env, "PATH");
        else process.env["PATH"] = previousPath;
      }
      // It starts the TypeScript server and analyses every property driver in
      // the repository, so its cost grows with the repository, not the change.
    },
    propertyTestTimeout(30_000),
  );
});

describe("test titles", () => {
  const source = [
    'describe("outer", () => {',
    '  test("sibling", () => {});',
    "",
    "  test(",
    "    `per fixture (${name})`,",
    "    async () => {",
    "      await fc.assert(",
    "        prop,",
    "        propertyConfig({ numRuns: 4 }),",
    "      );",
    "    },",
    "  );",
    "});",
  ];

  test("read the enclosing titles by indentation, as written", () => {
    expect(enclosingTitles(source, 9)).toEqual([
      "outer",
      "per fixture (${name})",
    ]);
    expect(enclosingTitles(source, 2)).toEqual(["outer"]);
  });

  test("turn a template title into a -t pattern", () => {
    expect(titlePattern("per fixture (${name})")).toBe("per fixture \\(.*\\)");
    expect(
      new RegExp(titlePattern("per fixture (${name})")).test(
        "per fixture (a.docx)",
      ),
    ).toBe(true);
  });
});

describe("per-test-file seed registry", () => {
  test(
    "split and join preserve generated registries",
    async () => {
      const fragment = fc
        .array(fc.constantFrom("a", "é", "%", "_", "😀"), {
          minLength: 1,
          maxLength: 8,
        })
        .map((value) => value.join(""));
      const key = fc
        .tuple(fragment, fragment)
        .map(
          ([file, title]) => `scripts/${file}.test.ts::${title}::nested title`,
        );
      await assertProperty(
        fc.property(
          fc.dictionary(
            key,
            fc.array(
              fc.record({
                seed: fc.integer(),
                note: fc.constant("generated registry"),
                date: fc.constant("2026-10-03"),
              }),
              { minLength: 1, maxLength: 3 },
            ),
            { maxKeys: 12 },
          ),
          (registry) => {
            expect(joinPinnedSeeds(splitPinnedSeeds(registry))).toEqual(
              registry,
            );
            for (const file of Object.keys(splitPinnedSeeds(registry)))
              expect(seedFileFor(testFileForSeedFile(file))).toBe(file);
          },
        ),
        { numRuns: 80, id: "split and join preserve generated registries" },
      );
    },
    propertyTestTimeout(10_000),
  );

  test("duplicate and escaped duplicate JSON keys are refused", () => {
    for (const source of [
      '{"title":[],"title":[]}',
      '{"title":[],"\\u0074itle":[]}',
    ]) {
      expect(() => parseSeedTitles(source, "probe.json")).toThrow(
        "Duplicate seed key",
      );
    }
  });

  test("alternate path escapes cannot duplicate one driving test", () => {
    const file = seedFileFor("scripts/probe.test.ts");
    expect(testFileForSeedFile(file)).toBe("scripts/probe.test.ts");
    expect(() => testFileForSeedFile(file.replace("%2F", "%2f"))).toThrow(
      "Noncanonical",
    );
    expect(() =>
      testFileForSeedFile(file.replace("scripts", "%73cripts")),
    ).toThrow("Noncanonical");
    expect(() => seedFileFor("../probe.test.ts")).toThrow(
      "Invalid seed test path",
    );
  });

  test("per-file readers preserve entries and refuse the monolithic registry", () => {
    const root = mkdtempSync(path.join(tmpdir(), "folio-seed-registry-"));
    try {
      mkdirSync(path.join(root, PROPERTY_SEEDS_FILE), { recursive: true });
      const registry = {
        "scripts/probe.test.ts::title": [
          { seed: 7, path: "0:1", note: "sample", date: "2026-10-03" },
        ],
      };
      for (const [file, titles] of Object.entries(splitPinnedSeeds(registry)))
        writeFileSync(path.join(root, file), JSON.stringify(titles));
      expect(readSeedRegistry(root)).toEqual(registry);
      writeFileSync(path.join(root, "test/property-seeds.json"), "{}");
      expect(() => readSeedRegistry(root)).toThrow("must not exist");
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });

  test("driver guards reject absent files and orphan property IDs", async () => {
    const entries = [{ seed: 7, note: "sample", date: "2026-10-03" }];
    const registry = { "scripts/probe.test.ts::title": entries };
    expect(
      await registryDriverProblems(registry, () => {
        throw new TypeError("missing");
      }),
    ).toContain("scripts/probe.test.ts::title: no such file");
    expect(
      await registryDriverProblems(
        registry,
        () =>
          'import { assertProperty } from "../test/property-testing"; test("title", () => { assertProperty(p, { id: "other" }); });',
      ),
    ).toContain(
      "scripts/probe.test.ts::title: property ID must select exactly one registry driver",
    );
    expect(
      await registryDriverProblems(
        registry,
        () =>
          'import { assertProperty } from "../test/property-testing"; describe("outer", () => { test("different display", () => { assertProperty(p, { id: "title" }); }); });',
      ),
    ).toEqual([]);
  });

  test("driver guards reject duplicate IDs across driver kinds and import forms", async () => {
    const prefix =
      'import { assertProperty as check } from "../test/property-testing";\nimport * as properties from "../test/property-testing";\n';
    for (const driver of [
      "assertProperty",
      "assertKnownProperty",
      "assertPinnedProperty",
    ]) {
      const source =
        prefix +
        `check(p, { id: "stable" });\nproperties.${driver}(p, { id: "stable" });`;
      expect(
        duplicatePropertyDriverIds(
          await propertyDriverIds(source, "scripts/probe.test.ts"),
        ),
      ).toEqual(["stable: duplicate property ID at lines 3 and 4"]);
      expect(
        await registryDriverProblems(
          {
            "scripts/probe.test.ts::stable": [
              { seed: 7, note: "sample", date: "2026-10-03" },
            ],
          },
          () => source,
        ),
      ).toEqual([
        "scripts/probe.test.ts::stable: property ID must select exactly one registry driver",
      ]);
      expect(
        duplicatePropertyDriverIds(
          await propertyDriverIds(
            source.replace(
              'id: "stable" });\nproperties.',
              'id: "distinct" });\nproperties.',
            ),
            "scripts/probe.test.ts",
          ),
        ),
      ).toEqual([]);
    }
  });

  test("driver guards reject escaped values while respecting lexical scope and type references", async () => {
    const prefix =
      'import { assertProperty as check } from "../test/property-testing";\nimport * as properties from "../test/property-testing";\n';
    const direct = 'check(p, { id: "stable" });';
    for (const escaped of [
      "const alias = check; alias(p, { id: 'stable' });",
      "consume(check);",
      "const drivers = { check };",
      "export { check };",
      "const alias = properties.assertProperty; alias(p, { id: 'stable' });",
      "const { assertProperty: alias } = properties; alias(p, { id: 'stable' });",
      "const alias = properties; alias.assertProperty(p, { id: 'stable' });",
      "properties['assertProperty'](p, { id: 'stable' });",
    ]) {
      const source = prefix + direct + escaped;
      expect(
        await propertyDriverReferenceProblems(source, "scripts/probe.test.ts"),
      ).toHaveLength(1);
      expect(
        (
          await registryDriverProblems(
            {
              "scripts/probe.test.ts::stable": [
                { seed: 7, note: "sample", date: "2026-10-03" },
              ],
            },
            () => source,
          )
        ).length,
      ).toBeGreaterThan(0);
    }
    const source =
      prefix +
      direct +
      `
      type Driver = typeof check;
      type Namespace = typeof properties;
      properties.assertPinnedProperty(p, { id: "pinned" });
      function local(check, properties) {
        check(p, { id: "stable" });
        properties.assertProperty(p, { id: "stable" });
      }
    `;
    expect(
      await propertyDriverReferenceProblems(source, "scripts/probe.test.ts"),
    ).toEqual([]);
    expect(
      (await propertyDriverIds(source, "scripts/probe.test.ts")).map(
        ({ id }) => id,
      ),
    ).toEqual(["stable", "pinned"]);
  });

  test("ID discovery follows imported aliases and ignores strings, declarations and unrelated functions", async () => {
    const source = `
      import { assertProperty as check } from "../test/property-testing";
      import * as properties from "../test/property-testing";
      check(p, { id: "aliased" });
      properties.assertPinnedProperty(p, { id: "pinned" });
      const fixture = 'check(p, { id: "string" })';
      function assertProperty(p) {}
      assertProperty(p);
    `;
    expect(
      (await propertyDriverIds(source, "probe.test.ts")).map(({ id }) => id),
    ).toEqual(["aliased", "pinned"]);
    const prefix =
      'import { assertProperty } from "../test/property-testing"; ';
    expect(
      (
        await propertyDriverIds(
          prefix + 'assertProperty(p, { ...parameters, "id": "final" })',
          "probe.test.ts",
        )
      ).at(0)?.id,
    ).toBe("final");
    for (const call of [
      "assertProperty(p)",
      "assertProperty(p, {})",
      "assertProperty(p, { id: computed })",
      'assertProperty(p, { id: "first", id: "second" })',
      'assertProperty(p, { id: "first", id })',
      'assertProperty(p, { id: "first", ...override })',
      'assertProperty(p, { id: "first", [key]: "override" })',
    ])
      expect(
        (await propertyDriverIds(prefix + call, "probe.test.ts")).at(0)?.id,
      ).toBeUndefined();
  });
});
