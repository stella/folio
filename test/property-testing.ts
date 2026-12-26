import { panic } from "better-result";
import * as fc from "fast-check";

import { numRunsFactor } from "./property-run-factor";

export { propertyTestTimeout } from "./property-timeout";
import {
  PROPERTY_SEEDS_FILE,
  readSeedRegistry,
  seedFileFor,
} from "./seed-registry";

export { PROPERTY_SEEDS_FILE, seedFileFor } from "./seed-registry";
import { appendFileSync, readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

import { commitSeed } from "./commit-seed";
import {
  failureMarker,
  failureRecord,
  logFailureMarker,
  writeFailureRecord,
} from "./consumer-scenarios/support/failure-fingerprints";
import { reportFuzzHealth } from "./consumer-scenarios/support/fuzz-health";
import { classifyFuzzRun } from "./fuzz-health";
import { statedTestBudget } from "./property-budget";
import {
  EXPLORATION_DIR_ENV,
  type ExplorationContext,
  explorationFailureReports,
  explorationReportsOnly,
  isExplorationFailure,
  pinnedReplayPath,
  type SeedSource,
} from "./property-exploration";
import {
  CASE_ENV,
  counterexampleDigest,
  formatReplayCommand,
  PATH_ENV,
  SEED_ENV,
} from "./replay-command";

/**
 * Shared fast-check configuration for the repo's property tests. Every
 * `fc.assert` goes through `propertyConfig` (or `assertProperty`), which
 * centralizes:
 *
 *  1. Longer nightly runtime. `PROPERTY_TEST_NUM_RUNS_FACTOR` scales every
 *     property's `numRuns` (the nightly job sets 10; PR CI raises it for the
 *     property files a change touches, see scripts/property-areas.ts). Unset,
 *     the factor is 1.
 *
 *  2. One seed per commit. Under CI a property with no seed of its own runs
 *     under a seed derived from the commit (`GITHUB_SHA`, else `git rev-parse
 *     HEAD`), its own call site and the factor, so each property searches its
 *     own sequence, every commit searches afresh, and a rerun of the same
 *     commit replays exactly: a red run stays red instead of passing on rerun.
 *     `PROPERTY_TEST_SEED_SALT` (the nightly sets its run id) mixes in more.
 *     Locally fast-check picks a random seed.
 *
 *  3. Replayable failures. A failing property's message ends with a replay
 *     line, `cd <package> && PROPERTY_TEST_SEED=… PROPERTY_TEST_PATH=… bun
 *     test <file> -t '<test>'`, and under CI a `PROPERTY_FAILURE {json}` line
 *     that scripts/nightly-failure-issues.ts turns into an issue. Verbose
 *     reporting is on under CI so the log lists every shrunk failing value.
 *     `PROPERTY_TEST_SEED` pins the seed for every property in the run (a seed
 *     sweep iterates it); `PROPERTY_TEST_PATH` jumps straight to a
 *     counterexample of the property running under that seed. A property that
 *     pins its own `seed` keeps it. With both set, the run replays that one
 *     case and skips the property's pinned seeds. The replay line also
 *     carries `PROPERTY_TEST_CASE`, the counterexample's digest
 *     (test/replay-command.ts): a replay whose path leads to another case,
 *     because the generator changed, fails as stale instead of passing.
 *
 *  4. Pinned regression seeds. Each test/property-seeds/ file maps
 *     explicit property IDs to seeds. Readers join `<repo-relative file>::<id>`
 *     for lookup. Entries carry seeds and optional counterexample paths that
 *     once failed. `assertProperty`
 *     replays each of them before the property's generated runs, in every
 *     environment: a pin with a path replays that one case, a pin without
 *     one its seed's whole run; `propertyConfig` refuses a property that has pinned seeds
 *     but is not asserted through `assertProperty`.
 *
 *  5. Exploration reports. With `FOLIO_FUZZ_EXPLORATION=report` under CI (pull
 *     requests and merge groups), a failure of the generated pass that only a
 *     commit- or fast-check-chosen seed found logs its FOLIO_FAILURE and
 *     PROPERTY_FAILURE lines marked `exploration`, writes its failure record
 *     to `FOLIO_FUZZ_EXPLORATION_DIR`, and passes. Pinned, caller and
 *     environment seeds, replay paths and `examples` still fail
 *     (test/property-exploration.ts).
 *
 *  6. Bounded runs. Inside a Bun test that states its budget (the test's
 *     timeout argument or the file's `setDefaultTimeout`, see
 *     test/property-budget.ts), counted from the test's first run, shrinking
 *     stops at `SHRINK_BUDGET_SHARE` of that budget and every run at
 *     `RUN_BUDGET_SHARE`. A failure is then reported with the counterexample
 *     shrunk so far, before Bun's own timeout, and nothing keeps running into
 *     the next test. A run stopped before all its planned cases ran fails and
 *     says how many ran.
 */

const SEED_SALT_ENV = "PROPERTY_TEST_SEED_SALT";

/** fast-check's own default when a property does not specify `numRuns`. */
const FAST_CHECK_DEFAULT_NUM_RUNS = 100;

/** Longest counterexample carried in the machine-readable failure line. */
const MAX_REPORTED_COUNTEREXAMPLE = 4_000;

/** Longest counterexample a suggested pin carries by value. */
const MAX_PINNED_COUNTEREXAMPLE = 4_000;

/** Longest failure detail a reported (not failing) finding prints. */
const MAX_REPORTED_FAILURE = 4_000;

const SELF = fileURLToPath(import.meta.url);
const REPO_ROOT = path.resolve(path.dirname(SELF), "..");

const readSeed = (raw: string | undefined): number | undefined => {
  if (raw === undefined || raw === "") {
    return undefined;
  }
  const parsed = Number(raw);
  // An unreadable seed must not silently turn into fast-check's own random
  // one: a sweep would then report a "failing seed" nothing can replay.
  if (!Number.isInteger(parsed)) {
    throw new Error(
      `${SEED_ENV} must be an integer, received ${JSON.stringify(raw)}.`,
    );
  }
  return parsed;
};

/**
 * The seed every property in this process runs under, or `undefined` when
 * fast-check should pick its own.
 */
export const propertyTestSeed = (): number | undefined =>
  readSeed(process.env[SEED_ENV]);

// Treat the common CI values as enabled, but honor an explicit opt-out
// (`CI=false`/`0`) so verbose reporting can be silenced locally.
const isCi = (): boolean => {
  const raw = process.env["CI"];
  return raw !== undefined && raw !== "" && raw !== "false" && raw !== "0";
};

// ---------------------------------------------------------------------------
// Call sites and test titles
// ---------------------------------------------------------------------------

type CallSite = {
  /** Absolute path of the file that called in. */
  absolute: string;
  /** Repo-relative path, `/`-separated. */
  file: string;
  line: number;
};

const FRAME =
  /\(?((?:file:\/\/)?(?:\/|[A-Za-z]:[\\/])[^()]*?):(\d+):\d+\)?\s*$/;

const parseFrame = (
  frame: string,
): { absolute: string; line: number } | undefined => {
  const match = FRAME.exec(frame);
  if (match === null) {
    return undefined;
  }
  const raw = match[1] as string;
  return {
    absolute: raw.startsWith("file://") ? fileURLToPath(raw) : raw,
    line: Number(match[2]),
  };
};

type Frame = { absolute: string; line: number };

/** The stack frames outside this module, innermost first. */
const outsideFrames = (): Frame[] => {
  const limit = Error.stackTraceLimit;
  Error.stackTraceLimit = 64;
  const stack = new Error("call site").stack ?? "";
  Error.stackTraceLimit = limit;
  return stack
    .split("\n")
    .slice(1)
    .map(parseFrame)
    .filter(
      (frame): frame is Frame => frame !== undefined && frame.absolute !== SELF,
    );
};

/**
 * The test-file line that called into this module: the first frame outside it
 * that is a `*.test.ts(x)` file, else the first frame outside it.
 */
const callSite = (): CallSite | undefined => {
  const frames = outsideFrames();
  const frame =
    frames.find((candidate) => /\.test\.tsx?$/.test(candidate.absolute)) ??
    frames[0];
  if (frame === undefined) {
    return undefined;
  }
  return {
    ...frame,
    file: path.relative(REPO_ROOT, frame.absolute).replaceAll("\\", "/"),
  };
};

const sourceLines = new Map<string, readonly string[]>();

const linesOf = (absolute: string): readonly string[] => {
  let lines = sourceLines.get(absolute);
  if (lines === undefined) {
    try {
      lines = readFileSync(absolute, "utf8").split("\n");
    } catch {
      lines = [];
    }
    sourceLines.set(absolute, lines);
  }
  return lines;
};

const indentOf = (text: string): number =>
  text.length - text.trimStart().length;

const OPENER = /^\s*(?:describe|test|it)\b[\w.]*(?:\([^()]*\))?\(\s*(.*)$/;
const TITLE = /^(["'`])((?:\\.|(?!\1)[^\\])*)\1/;

/** The title a `describe`/`test`/`it` opener at `index` gives, as written. */
const openerTitle = (
  lines: readonly string[],
  index: number,
): string | undefined => {
  const opener = OPENER.exec(lines[index] ?? "");
  if (opener === null) {
    return undefined;
  }
  let rest = (opener[1] as string).trim();
  for (let next = index + 1; rest === "" && next < lines.length; next += 1) {
    rest = (lines[next] as string).trim();
  }
  return TITLE.exec(rest)?.[2];
};

/**
 * The `describe`/`test` titles enclosing `line` (1-based), outermost first,
 * read from the formatted source by indentation. Titles are as written, so a
 * template title keeps its `${…}` placeholders.
 */
export const enclosingTitles = (
  lines: readonly string[],
  line: number,
): string[] => {
  let indent = indentOf(lines[line - 1] ?? "");
  const titles: string[] = [];
  for (let index = line - 2; index >= 0 && indent > 0; index -= 1) {
    const text = lines[index] as string;
    if (
      text.trim() === "" ||
      indentOf(text) >= indent ||
      /^\s*[)}\]]/.test(text)
    ) {
      continue;
    }
    indent = indentOf(text);
    const title = openerTitle(lines, index);
    if (title !== undefined) {
      titles.unshift(title);
    }
  }
  return titles;
};

type PropertyIdentity = {
  site: CallSite | undefined;
  /** Stable registry identity, independent of describe nesting or display titles. */
  id: string | undefined;
  /** The enclosing test's title as written, when one could be read. */
  title: string | undefined;
  /** `<file>::<id>`, the joined seed-registry key. */
  key: string | undefined;
};

const identify = (): PropertyIdentity => {
  const site = callSite();
  if (site === undefined) {
    return { site, id: undefined, title: undefined, key: undefined };
  }
  const title = enclosingTitles(linesOf(site.absolute), site.line).at(-1);
  return {
    site,
    id: title,
    title,
    key: title === undefined ? undefined : `${site.file}::${title}`,
  };
};

const identifyProperty = (id: string): PropertyIdentity => {
  if (typeof id !== "string" || id.trim() === "")
    return panic("A property needs an explicit ID.");
  const { site, title } = identify();
  if (site === undefined)
    return panic("A property ID needs an attributable source file.");
  return { site, id, title, key: `${site.file}::${id}` };
};

// ---------------------------------------------------------------------------
// Pinned regression seeds
// ---------------------------------------------------------------------------

export type ExpectedPropertyFailure = {
  family: string;
  fingerprint: string;
};

export type KnownPropertyFailure<Ts> = ExpectedPropertyFailure & {
  matches?: (value: Ts) => boolean;
};

export type PinnedSeed = {
  seed: number;
  path?: string;
  /**
   * The digest of the counterexample `path` leads to (`counterexampleDigest`).
   * A replay that reaches another case fails as a stale pin: the generator
   * changed, and the pin no longer checks what it was recorded for.
   */
  digest?: string;
  /** The counterexample by value (`fc.stringify`), for a pin a fix recorded. */
  counterexample?: string;
  /** Why a pin without a path should be re-recorded or removed. */
  removal?: string;
  note: string;
  date: string;
  expectedFailure?: ExpectedPropertyFailure;
};

/**
 * `PROPERTY_PIN_DIGESTS=<file>` appends, for every pin with a path that
 * replays, `{ key, seed, path, digest }` of the case it reached (one JSON line
 * each), instead of checking the pin's digest; scripts/property-pin-digests.ts
 * writes them into test/property-seeds/. `PROPERTY_PINS_ONLY=1` skips the
 * generated passes, so a recording run replays pins alone.
 */
export const PIN_DIGESTS_ENV = "PROPERTY_PIN_DIGESTS";
export const PINS_ONLY_ENV = "PROPERTY_PINS_ONLY";

const pinDigestsFile = (): string | undefined => {
  const file = process.env[PIN_DIGESTS_ENV];
  return file === undefined || file === "" ? undefined : file;
};
const pinsOnly = (): boolean => process.env[PINS_ONLY_ENV] === "1";

/** The digest a replay of `pinned` must reach, when it records one. */
const pinnedDigest = (pinned: PinnedSeed | undefined): string | undefined =>
  pinned?.path !== undefined &&
  pinned.path !== "" &&
  pinned.digest !== undefined &&
  pinDigestsFile() === undefined
    ? pinned.digest
    : undefined;

let pinnedSeeds: Record<string, readonly PinnedSeed[]> | undefined;

/** Joined per-file registry, keyed `<file>::<id>`. */
export const readPinnedSeeds = (): Record<string, readonly PinnedSeed[]> => {
  if (pinnedSeeds === undefined) {
    pinnedSeeds = readSeedRegistry();
  }
  return pinnedSeeds;
};

let pinnedSeedsOverride: Record<string, readonly PinnedSeed[]> | undefined;

/** Stand in for test/property-seeds/ (this module's own tests); `undefined` restores it. */
export const overridePinnedSeedsForTesting = (
  seeds: Record<string, readonly PinnedSeed[]> | undefined,
): void => {
  pinnedSeedsOverride = seeds;
};

const pinnedFor = (key: string | undefined): readonly PinnedSeed[] =>
  key === undefined
    ? []
    : ((pinnedSeedsOverride ?? readPinnedSeeds())[key] ?? []);

// ---------------------------------------------------------------------------
// Replay reporting
// ---------------------------------------------------------------------------

const packageDirOf = (absolute: string): string => {
  let dir = path.dirname(absolute);
  while (dir.startsWith(REPO_ROOT) && dir !== REPO_ROOT) {
    try {
      readFileSync(path.join(dir, "package.json"));
      return dir;
    } catch {
      dir = path.dirname(dir);
    }
  }
  return REPO_ROOT;
};

/** A `bun test -t` pattern for a title as written: `${…}` matches anything. */
export const titlePattern = (title: string): string =>
  title
    .split(/\$\{[^}]*\}/)
    .map((part) => part.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"))
    .join(".*");

type Replay = { seed: number; path: string | null; counterexample?: unknown };

const replayCommand = (identity: PropertyIdentity, replay: Replay): string => {
  const { site, title } = identity;
  const packageDir =
    site === undefined ? undefined : packageDirOf(site.absolute);
  return formatReplayCommand({
    dir:
      packageDir === undefined || packageDir === REPO_ROOT
        ? ""
        : path.relative(REPO_ROOT, packageDir).replaceAll("\\", "/"),
    ...(site === undefined || packageDir === undefined
      ? {}
      : {
          file: path.relative(packageDir, site.absolute).replaceAll("\\", "/"),
        }),
    ...(site === undefined || title === undefined
      ? {}
      : { pattern: titlePattern(title) }),
    seed: replay.seed,
    path: replay.path,
    ...(replay.counterexample === undefined || replay.counterexample === null
      ? {}
      : { digest: counterexampleDigest(replay.counterexample) }),
    factor: numRunsFactor(),
  });
};

const truncate = (text: string, max: number): string =>
  text.length > max
    ? `${text.slice(0, max)}… (${String(text.length - max)} more characters)`
    : text;

const errorText = (error: unknown): string => {
  if (error instanceof Error) {
    return error.message;
  }
  return typeof error === "string" ? error : fc.stringify(error);
};

// ---------------------------------------------------------------------------
// Run budgets
// ---------------------------------------------------------------------------

/**
 * Shares of a test's stated budget, counted from the test's first run. Once a
 * case has failed, shrinking stops at the first, so the failure is reported
 * well before Bun's own timeout. A run that has found nothing stops at the
 * second, after the case in flight: close to the budget, so a property that
 * merely runs long fails only where it would have timed out, and never keeps
 * running into later tests.
 */
const SHRINK_BUDGET_SHARE = 0.9;
const RUN_BUDGET_SHARE = 0.95;

type RunBudget = {
  /** The budget the test states, in milliseconds. */
  budgetMs: number;
  /** Real time this test's runs have spent, in milliseconds. */
  spentMs: number;
  /** The clock reading the last count started from, and whether it was fake. */
  mark: { at: number; fake: boolean };
};

/** Budgets of the tests running now, by test definition. */
const runningTests = new Map<string, RunBudget>();

type OnTestFinished = (callback: () => void) => void;

/**
 * Bun's `onTestFinished` and fake-timer state, loaded once this module is;
 * absent outside Bun (the Playwright specs import this module too) and until
 * the import settles, which is before any test runs.
 */
let onTestFinished: OnTestFinished | undefined;
let fakeTimers: () => boolean = () => false;
if (process.versions["bun"] !== undefined) {
  void import("bun:test").then((bunTest) => {
    onTestFinished = bunTest.onTestFinished;
    fakeTimers = () => bunTest.jest.isFakeTimers();
    return bunTest;
  });
}

/**
 * Real time `budget`'s test has spent so far. Fake timers move every clock a
 * test can read, so a stretch that starts or ends under them is not counted:
 * a property that drives a fake clock is left to Bun's own timeout.
 */
const spent = (budget: RunBudget): number => {
  const mark = { at: Date.now(), fake: fakeTimers() };
  if (!mark.fake && !budget.mark.fake)
    budget.spentMs += Math.max(0, mark.at - budget.mark.at);
  budget.mark = mark;
  return budget.spentMs;
};

/**
 * The budget of the Bun test this run belongs to, or `undefined` outside a
 * running test or when the test states none. Every run of one test shares
 * one budget, so pinned replays and several properties in a test add up.
 */
const runBudget = (): RunBudget | undefined => {
  const test = statedTestBudget(outsideFrames());
  if (test?.budgetMs === undefined) return undefined;
  const running = runningTests.get(test.key);
  // A test that outlived its budget has ended (Bun timed it out), so a later
  // run of the same definition is a new test with a budget of its own.
  if (running !== undefined && spent(running) <= running.budgetMs)
    return running;
  const register = onTestFinished;
  if (register === undefined) return undefined;
  try {
    register(() => {
      runningTests.delete(test.key);
    });
  } catch {
    // Not inside a running Bun test (a property asserted while files load).
    return undefined;
  }
  const budget = {
    budgetMs: test.budgetMs,
    spentMs: 0,
    mark: { at: Date.now(), fake: fakeTimers() },
  };
  runningTests.set(test.key, budget);
  return budget;
};

/**
 * Time left before `budget`'s run share is spent, for fast-check's own limit
 * on a configuration a caller asserts directly; at least 1 ms so fast-check
 * stops at once.
 */
const remainingMs = (budget: RunBudget): number =>
  Math.max(1, budget.budgetMs * RUN_BUDGET_SHARE - spent(budget));

/**
 * Each budgeted configuration's budget, and the same configuration without
 * fast-check's own limit, for runs this module bounds itself.
 */
const budgetedConfigs = new WeakMap<
  object,
  { budget: RunBudget; withoutLimit: object }
>();

const budgetText = (budget: RunBudget | undefined, share: number): string =>
  budget === undefined
    ? "its time limit"
    : `${String(Math.round(share * 100))}% of the test's ${String(budget.budgetMs)} ms budget`;

/**
 * `property`, stopped as fast-check's own time limit stops a run, by the real
 * time its test has spent: before any further case once the run share of
 * `budget` is spent, and before any further shrink once a case has failed and
 * the shrink share is spent. A case already running finishes first.
 */
const shrinkBounded = <Ts>(
  property: fc.Property<Ts>,
  budget: RunBudget,
): fc.Property<Ts> => {
  let failed = false;
  return {
    generate: (mrng, runId) => property.generate(mrng, runId),
    shrink: (value) => property.shrink(value),
    run: async (value, context) => {
      const used = spent(budget);
      if (
        used >= budget.budgetMs * RUN_BUDGET_SHARE ||
        (failed && used >= budget.budgetMs * SHRINK_BUDGET_SHARE)
      ) {
        return new fc.PreconditionFailure(true);
      }
      const outcome = await property.run(value, context);
      if (outcome !== null && !(outcome instanceof fc.PreconditionFailure))
        failed = true;
      return outcome;
    },
  };
};

/** A pin whose path no longer leads to the counterexample it was recorded for. */
class StalePinError extends Error {
  constructor(
    registryFile: string,
    pinned: PinnedSeed,
    expected: string,
    replayed: string,
  ) {
    super(
      `Stale pin: seed ${String(pinned.seed)} path ${String(pinned.path)} in ${registryFile} leads to a case with digest ${replayed}, not the pinned counterexample's ${expected} (${pinned.note}). The generator changed since the pin was recorded, so it no longer replays its counterexample: re-record its path and digest, or remove it.`,
    );
    this.name = "StalePinError";
  }
}

/** A replay whose path no longer leads to the recorded counterexample. */
class StaleReplayError extends Error {
  constructor(expected: string, replayed: string) {
    super(
      `Stale replay: ${PATH_ENV} leads to a case with digest ${replayed}, not the recorded counterexample's ${expected} (${CASE_ENV}). The generator changed since the failure was recorded, so this replay proves nothing: run the property without ${PATH_ENV}, or record the failure again.`,
    );
    this.name = "StaleReplayError";
  }
}

/** The recorded counterexample's digest, when this run replays the case the environment names. */
const namedCaseDigest = (
  seed: number | undefined,
  replayPath: string | undefined,
): string | undefined => {
  const expected = process.env[CASE_ENV];
  return expected !== undefined &&
    expected !== "" &&
    namedCaseReplay() &&
    seed === propertyTestSeed() &&
    replayPath === process.env[PATH_ENV]
    ? expected
    : undefined;
};

/**
 * The error a replay of the case the environment names throws when the case
 * it ran first is not the recorded counterexample, whether it passed or not.
 */
const staleReplay = <Ts>(
  details: fc.RunDetails<Ts>,
  pinned: PinnedSeed | undefined,
  registryFile: string,
): Error | undefined => {
  const first = details.executionSummary.at(0);
  const pin = pinnedDigest(pinned);
  if (pinned !== undefined && pin !== undefined) {
    if (first === undefined) return undefined;
    const replayed = counterexampleDigest(first.value);
    return replayed === pin
      ? undefined
      : new StalePinError(registryFile, pinned, pin, replayed);
  }
  const expected = namedCaseDigest(details.seed, details.runConfiguration.path);
  if (expected === undefined || first === undefined) return undefined;
  const replayed = counterexampleDigest(first.value);
  return replayed === expected
    ? undefined
    : new StaleReplayError(expected, replayed);
};

/** Record the digest of the case a pin with a path reached (`PROPERTY_PIN_DIGESTS`). */
const recordPinDigest = <Ts>(
  identity: PropertyIdentity,
  pinned: PinnedSeed | undefined,
  details: fc.RunDetails<Ts>,
): void => {
  const file = pinDigestsFile();
  const first = details.executionSummary.at(0);
  if (
    file === undefined ||
    pinned?.path === undefined ||
    pinned.path === "" ||
    identity.key === undefined ||
    first === undefined
  )
    return;
  appendFileSync(
    file,
    `${JSON.stringify({
      key: identity.key,
      seed: pinned.seed,
      path: pinned.path,
      digest: counterexampleDigest(first.value),
    })}\n`,
  );
};

/** The failure text fast-check's own reporter would throw for `details`. */
const defaultReport = async <Ts>(
  details: fc.RunDetails<Ts>,
): Promise<string> => {
  let message = "Property failed";
  try {
    await fc.assert(
      fc.property(fc.constant(null), () => true),
      {
        numRuns: 1,
        noDefaultPlugins: true,
        noGlobalPlugins: true,
        plugins: [
          (index, store) => ({
            onAllRunsComplete: () =>
              fc
                .defaultReporter()<Ts>(index, store)
                .onAllRunsComplete?.(details),
          }),
        ],
      },
    );
  } catch (error) {
    if (error instanceof Error) message = error.message;
  }
  return message;
};

/**
 * A reporter that throws what fast-check would, plus the replay line and, for
 * a property with no pinned entry for this seed, the per-file seed entry
 * that would pin it. Under CI it also logs one machine-readable line.
 */
const replayReporter =
  <Ts>(
    identity: PropertyIdentity,
    pinned: PinnedSeed | undefined,
    exploration: ExplorationContext,
    budget?: RunBudget,
  ) =>
  async (details: fc.RunDetails<Ts>): Promise<void> => {
    const registryFile = identity.site
      ? seedFileFor(identity.site.file)
      : PROPERTY_SEEDS_FILE;
    recordPinDigest(identity, pinned, details);
    const stale = staleReplay(details, pinned, registryFile);
    if (stale !== undefined) throw stale;
    const health = classifyFuzzRun(details);
    reportFuzzHealth(health);
    // A run that gave up on skipped cases is interrupted too, but failed.
    if (details.interrupted && !details.failed) {
      // Fewer cases than planned is not a pass: the property never saw the rest.
      throw new Error(
        `${identity.key ?? identity.title ?? "Property"} ran ${String(details.numRuns)} of ${String(details.runConfiguration.numRuns)} planned cases before stopping at ${budgetText(budget, RUN_BUDGET_SHARE)}; every planned case must run: raise the test's stated budget or lower numRuns.`,
      );
    }
    if (health.status === "infrastructure") {
      throw new Error(`Fuzz infrastructure: ${health.detail}`);
    }
    const expected = pinned?.expectedFailure;
    if (!details.failed) {
      if (expected !== undefined) {
        throw new Error(
          `${expected.family} no longer reproduces: pinned seed ${String(pinned?.seed)} passes; remove expectedFailure from ${registryFile}.`,
        );
      }
      return;
    }
    if (expected !== undefined) {
      const marker = failureMarker({
        test: identity.key ?? identity.title ?? "property",
        seed: details.seed,
        path: details.counterexamplePath,
        repro: replayCommand(identity, {
          seed: details.seed,
          path: details.counterexamplePath,
          counterexample: details.counterexample,
        }),
        failure: details.errorInstance,
      });
      if (marker.fingerprint === expected.fingerprint) return;
      throw details.errorInstance;
    }
    const counterexamplePath = details.counterexamplePath;
    const explorationFailure = isExplorationFailure(
      exploration,
      counterexamplePath,
    );
    const reportOnly =
      explorationFailure &&
      explorationFailureReports(process.env, identity.site?.file);
    const replay = replayCommand(identity, {
      seed: details.seed,
      path: counterexamplePath,
      counterexample: details.counterexample,
    });
    const pinPath =
      counterexamplePath === null
        ? undefined
        : pinnedReplayPath(counterexamplePath, exploration.examples);
    const byValue =
      details.counterexample === null
        ? undefined
        : fc.stringify(details.counterexample);
    const entry = {
      seed: details.seed,
      ...(pinPath === undefined || pinPath === null
        ? {}
        : {
            path: pinPath,
            // The case the path reaches, by digest and, when short enough, by value.
            ...(details.counterexample === null
              ? {}
              : { digest: counterexampleDigest(details.counterexample) }),
            ...(byValue === undefined ||
            byValue.length > MAX_PINNED_COUNTEREXAMPLE
              ? {}
              : { counterexample: byValue }),
          }),
    };
    const lines = [await defaultReport(details), ""];
    if (details.interrupted) {
      lines.push(
        `Shrinking stopped at ${budgetText(budget, SHRINK_BUDGET_SHARE)}: the counterexample is the smallest found so far, and the replay below reproduces it.`,
      );
    }
    if (pinned !== undefined) {
      lines.push(
        `Pinned regression seed ${String(pinned.seed)} from ${registryFile} failed again (${pinned.note}).`,
      );
    }
    lines.push(`Replay: ${replay}`);
    if (
      explorationFailure &&
      !reportOnly &&
      explorationReportsOnly(process.env)
    )
      lines.push(
        `${identity.site?.file ?? "This file"} is added or changed by this change, so its generated cases fail the run instead of reporting.`,
      );
    const suggestPin =
      pinned === undefined && identity.key !== undefined && pinPath !== null;
    if (suggestPin) {
      lines.push(
        `Pin: add ${JSON.stringify(entry)} (with a note and date) under ${JSON.stringify(identity.id)} in ${registryFile}`,
      );
    }
    if (isCi()) {
      const marker = {
        ...failureMarker({
          test: identity.key ?? identity.title ?? "property",
          seed: details.seed,
          path: counterexamplePath,
          repro: replay,
          failure: details.errorInstance,
          counterexample: details.counterexample,
        }),
        // The generated value stays on the Pin line. Only its coordinates
        // travel with the marker, alongside the unmodified replay path.
        ...(suggestPin &&
        entry.path !== undefined &&
        entry.digest !== undefined &&
        entry.counterexample !== undefined
          ? { pin: { path: entry.path, digest: entry.digest } }
          : {}),
        ...(reportOnly ? { exploration: true as const } : {}),
      };
      logFailureMarker(marker);
      const record = failureRecord(marker, details.errorInstance, {
        flow: details.counterexample,
      });
      const directories = [
        process.env["FOLIO_PROPERTY_FAILURES_DIR"],
        reportOnly ? process.env[EXPLORATION_DIR_ENV] : undefined,
      ];
      for (const directory of directories) {
        if (directory !== undefined && directory !== "")
          writeFailureRecord(directory, record);
      }
      console.error(
        `PROPERTY_FAILURE ${JSON.stringify({
          file: identity.site?.file ?? null,
          line: identity.site?.line ?? null,
          test: identity.title ?? null,
          key: identity.key ?? null,
          seed: details.seed,
          path: counterexamplePath,
          numRunsFactor: numRunsFactor(),
          pinned: pinned !== undefined,
          ...(reportOnly ? { exploration: true } : {}),
          replay,
          counterexample: truncate(
            fc.stringify(details.counterexample),
            MAX_REPORTED_COUNTEREXAMPLE,
          ),
          error: truncate(errorText(details.errorInstance), 1_000),
        })}`,
      );
    }
    if (reportOnly) {
      // One annotation line on the run; the replay and pin lines follow it.
      console.error(
        `::warning title=Fuzz exploration finding::${identity.key ?? identity.title ?? "property"} failed on a generated case (reported, not failing this run). Replay: ${replay}`,
      );
      // The failing path shows the cause (message, diff, refusal); a reported
      // finding prints the same detail so its owner can read it without a replay.
      console.error(
        [
          ...lines,
          "",
          `Failure: ${truncate(errorText(details.errorInstance), MAX_REPORTED_FAILURE)}`,
        ].join("\n"),
      );
      return;
    }
    throw new Error(lines.join("\n"), { cause: details.errorInstance });
  };

// ---------------------------------------------------------------------------
// Seeds and parameters
// ---------------------------------------------------------------------------

/** The seed a property with no seed of its own runs under, or `undefined` to let fast-check pick. */
const defaultSeed = (identity: PropertyIdentity): number | undefined => {
  const explicit = propertyTestSeed();
  if (explicit !== undefined) {
    return explicit;
  }
  if (!isCi()) {
    return undefined;
  }
  const salt = [
    identity.site === undefined
      ? ""
      : `${identity.site.file}:${String(identity.site.line)}`,
    String(numRunsFactor()),
    process.env[SEED_SALT_ENV] ?? "",
  ].join("\0");
  return commitSeed(salt);
};

/**
 * `PROPERTY_TEST_PATH` for a property running under the `PROPERTY_TEST_SEED`
 * it was found with; otherwise the property's own `path`, if any.
 */
const envReplayPath = (
  seed: number | undefined,
  own: string | undefined,
): string | undefined => {
  const envPath = process.env[PATH_ENV];
  const applies =
    envPath !== undefined &&
    envPath !== "" &&
    seed !== undefined &&
    seed === propertyTestSeed();
  return applies ? envPath : own;
};

/**
 * Whether this process replays the one recorded case `PROPERTY_TEST_SEED`
 * and `PROPERTY_TEST_PATH` name. Such a replay runs that case alone: the
 * property's pinned seeds are checked by every other run.
 */
const namedCaseReplay = (): boolean =>
  propertyTestSeed() !== undefined && (process.env[PATH_ENV] ?? "") !== "";

/** The seed a run starts from and what chose it. */
const seedOf = <Ts>(
  params: fc.Parameters<Ts>,
  identity: PropertyIdentity,
  pinned: PinnedSeed | undefined,
): { seed: number | undefined; source: SeedSource } => {
  if (pinned !== undefined) return { seed: pinned.seed, source: "registry" };
  if (params.seed !== undefined) return { seed: params.seed, source: "caller" };
  const seed = defaultSeed(identity);
  if (propertyTestSeed() !== undefined) return { seed, source: "environment" };
  return { seed, source: seed === undefined ? "fast-check" : "commit" };
};

/** The seed, replay path and exploration context of one run. */
const runOf = <Ts>(
  params: fc.Parameters<Ts>,
  identity: PropertyIdentity,
  pinned: PinnedSeed | undefined,
): {
  seed: number | undefined;
  replayPath: string | undefined;
  exploration: ExplorationContext;
} => {
  const { seed, source } = seedOf(params, identity, pinned);
  const replayPath =
    pinned === undefined ? envReplayPath(seed, params.path) : pinned.path;
  return {
    seed,
    replayPath,
    exploration: {
      seedSource: source,
      replayPath: replayPath !== undefined && replayPath !== "",
      examples: params.examples?.length ?? 0,
    },
  };
};

/** What a run does once every case has run; it throws to fail the property. */
type Reporter<Ts> = (details: fc.RunDetails<Ts>) => Promise<void> | void;

/**
 * fast-check's parameters, plus a reporter that replaces this module's own
 * and a time limit that replaces the test's stated budget. A run stopped at
 * `timeLimitMs` before it found a failure fails.
 */
export type RunParameters<Ts> = Omit<
  fc.Parameters<Ts>,
  "noDefaultPlugins" | "noGlobalPlugins"
> & {
  reporter?: Reporter<Ts>;
  timeLimitMs?: number;
};

type ConfigOptions<Ts> = {
  pinned?: PinnedSeed | undefined;
  /** Wraps this module's reporter, for a runner that judges the outcome itself. */
  judge?: (report: Reporter<Ts>) => Reporter<Ts>;
  /** An exact number of cases, whatever the nightly factor. */
  numRuns?: number;
};

type RunPlugin<Ts> = NonNullable<fc.Parameters<Ts>["plugins"]>[number];

/** The plugins that report a run, which `runDetails` leaves to its caller. */
const reportPlugins = new WeakSet<object>();
const reportPlugin = <Ts>(report: Reporter<Ts>): RunPlugin<Ts> => {
  const plugin: RunPlugin<Ts> = () => ({ onAllRunsComplete: report });
  reportPlugins.add(plugin);
  return plugin;
};

const buildConfig = <Ts>(
  { reporter, timeLimitMs, plugins = [], ...params }: RunParameters<Ts>,
  identity: PropertyIdentity,
  { pinned, judge = (report) => report, numRuns }: ConfigOptions<Ts> = {},
): fc.Parameters<Ts> => {
  const { seed, replayPath, exploration } = runOf(params, identity, pinned);
  // A caller's own limit stands; otherwise the test's stated budget bounds the run.
  const budget = timeLimitMs === undefined ? runBudget() : undefined;
  // A recorded counterexample is judged here, whatever reporter the caller has.
  const report =
    reporter === undefined || pinned?.expectedFailure !== undefined
      ? judge(replayReporter<Ts>(identity, pinned, exploration, budget))
      : reporter;
  // fast-check's own limit reads the clock fake timers move.
  const limitMs =
    budget === undefined || fakeTimers() ? timeLimitMs : remainingMs(budget);
  // A pin with a path is one recorded case: replaying the rest of its run
  // repeats what the generated pass already explores, once per pin.
  const oneCase =
    pinned?.expectedFailure !== undefined ||
    (pinned?.path !== undefined && pinned.path !== "");
  const withoutLimit: fc.Parameters<Ts> = {
    verbose: isCi(),
    ...params,
    ...(seed === undefined ? {} : { seed }),
    ...(replayPath === undefined ? {} : { path: replayPath }),
    // The stale-replay and stale-pin checks read the case the replay ran first.
    ...(namedCaseDigest(seed, replayPath) === undefined &&
    pinnedDigest(pinned) === undefined &&
    (pinDigestsFile() === undefined || pinned?.path === undefined)
      ? {}
      : { verbose: fc.VerbosityLevel.VeryVerbose }),
    ...(oneCase
      ? { numRuns: 1, endOnFailure: true }
      : {
          numRuns:
            numRuns ??
            Math.ceil(
              (params.numRuns ?? FAST_CHECK_DEFAULT_NUM_RUNS) * numRunsFactor(),
            ),
        }),
    noDefaultPlugins: true,
    plugins: [...plugins, reportPlugin(report)],
  };
  if (limitMs === undefined) {
    if (budget !== undefined)
      budgetedConfigs.set(withoutLimit, { budget, withoutLimit });
    return withoutLimit;
  }
  const config: fc.Parameters<Ts> = {
    ...withoutLimit,
    plugins: [
      ...(withoutLimit.plugins ?? []),
      // A caller's reporter never turns a stopped run into a short pass.
      fc.interruptAfterTimeLimit(limitMs, { failOnInterrupt: true }),
    ],
  };
  if (budget !== undefined)
    budgetedConfigs.set(config, { budget, withoutLimit });
  return config;
};

/**
 * Build the `fc.assert` parameters for a property test: pass the per-test
 * tuning you want in PR CI (typically just `numRuns`) and this scales it for
 * the nightly sweep, seeds it per commit under CI, enables verbose reporting
 * under CI and makes a failure print its replay line.
 *
 * ```ts
 * await fc.assert(fc.property(arb, predicate), propertyConfig({ numRuns: 200 }));
 * ```
 */
export const propertyConfig = <Ts extends Drawn>(
  params: RunParameters<Ts> = {},
): fc.Parameters<Ts> => configFor(params, identify(), false);

const configFor = <Ts>(
  params: RunParameters<Ts>,
  identity: PropertyIdentity,
  viaAssertProperty: boolean,
  options: ConfigOptions<Ts> = {},
): fc.Parameters<Ts> => {
  if (!viaAssertProperty && pinnedFor(identity.key).length > 0) {
    throw new Error(
      `${String(identity.key)} has pinned seeds in ${PROPERTY_SEEDS_FILE}, which only replay through ` +
        "assertProperty: write `assertProperty(property, { id, numRuns })` instead of " +
        "`fc.assert(property, propertyConfig({ numRuns }))`.",
    );
  }
  return buildConfig(params, identity, options);
};

/**
 * Exactly the stated cases, once each and in order: a control beside a
 * test-only break reads fixed scenarios, so no generated case, nightly
 * factor, per-commit seed or run budget applies to it.
 */
const exampleParameters = <Ts>(examples: readonly Ts[]): fc.Parameters<Ts> => ({
  numRuns: examples.length,
  examples: [...examples],
  endOnFailure: true,
});

/** The values a property draws, one per arbitrary: a tuple, never a plain array. */
export type Drawn = [unknown, ...unknown[]];

/** Check a property on exactly `examples`; the details name a failing case. */
export const checkExamples = async <Ts extends Drawn>(
  property: fc.Property<Ts>,
  examples: readonly Ts[],
): Promise<fc.RunDetails<Ts>> =>
  await runDetails(property, exampleParameters(examples));

/**
 * Run `property` and return how it went, failed or not. The caller judges the
 * run, so nothing reports it: a check that expects a failure is no finding.
 */
export const runDetails = async <Ts extends Drawn>(
  property: fc.Property<Ts>,
  params: fc.Parameters<NoInfer<Ts>> = {},
): Promise<fc.RunDetails<Ts>> => {
  let details: fc.RunDetails<Ts> | undefined;
  try {
    await fc.assert(property, {
      ...params,
      noDefaultPlugins: true,
      plugins: [
        ...(params.plugins ?? []).filter(
          (plugin) => !reportPlugins.has(plugin),
        ),
        () => ({
          onAllRunsComplete: (result) => {
            details = result;
          },
        }),
      ],
    });
  } catch (error) {
    // A reporter that throws has judged a finished run; the caller judges it here.
    if (details === undefined) throw error;
  }
  return details ?? panic("fast-check completed a run without its details");
};

/**
 * Assert a property on exactly `examples`: a failing case throws with the
 * case and its error.
 */
export const assertExamples = async <Ts extends Drawn>(
  property: fc.Property<Ts>,
  examples: readonly Ts[],
): Promise<void> => {
  await fc.assert(property, exampleParameters(examples));
};

/**
 * `fc.assert(property, propertyConfig(params))`, after first replaying every
 * seed test/property-seeds/ pins for the calling test.
 */
export type PropertyParameters<Ts> = RunParameters<Ts> & { id: string };

export const assertProperty = async <Ts extends Drawn>(
  property: fc.Property<Ts>,
  { id, ...params }: PropertyParameters<Ts>,
): Promise<void> => {
  const identity = identifyProperty(id);
  const pinned = namedCaseReplay() ? [] : pinnedFor(identity.key);
  // Examples run in the generated pass; including them in a pinned replay
  // shifts fast-check's path indices away from the recorded counterexample.
  const replays = pinned.map((entry) =>
    buildConfig({ ...params, examples: [] }, identity, { pinned: entry }),
  );
  if (pinsOnly()) {
    await runConfiguredProperty(property, replays);
    return;
  }
  const generated = configFor(params, identity, true);
  await runConfiguredProperty(property, [...replays, generated]);
};

/** Run the raw law for pinned seeds and require every recorded cause in generated cases. */
export type KnownPropertyParameters<Ts> = PropertyParameters<Ts> & {
  expectedFailures: readonly KnownPropertyFailure<Ts>[];
};

export const assertKnownProperty = async <Ts extends Drawn>(
  property: fc.Property<Ts>,
  { id, expectedFailures, ...params }: KnownPropertyParameters<Ts>,
): Promise<void> => {
  if (expectedFailures.length === 0)
    throw new Error("Known property requires a recorded cause");
  const identity = identifyProperty(id);
  const seen = new Set<KnownPropertyFailure<Ts>>();
  const search: fc.Property<Ts> = {
    generate: (mrng, runId) => property.generate(mrng, runId),
    shrink: (value) => property.shrink(value),
    run: async (value, context) => {
      const outcome = await property.run(value, context);
      if (outcome === null || outcome instanceof fc.PreconditionFailure)
        return outcome;
      const marker = failureMarker({
        test: identity.key ?? identity.title ?? "property",
        seed: 0,
        repro: "",
        failure: outcome.error,
      });
      const matched = expectedFailures.filter(
        (expected) =>
          expected.fingerprint === marker.fingerprint &&
          (expected.matches === undefined || expected.matches(value)),
      );
      if (matched.length === 0) return outcome;
      for (const expected of matched) seen.add(expected);
      return null;
    },
  };
  const { reporter: _reporter, ...searchParams } = params;
  const generated = configFor(searchParams, identity, true, {
    judge: (report) => async (details) => {
      await report(details);
      // Reported without failing: the search stopped at that case, so the
      // recorded causes it had not reached yet prove nothing.
      if (details.failed) return;
      const missing = expectedFailures.filter(
        (expected) => !seen.has(expected),
      );
      if (missing.length > 0) {
        throw new Error(
          `${missing.map(({ family, fingerprint }) => `${family}:${fingerprint}`).join(", ")} no longer reproduces: fixed: set this kind to holds.`,
        );
      }
    },
  });
  const replays = (namedCaseReplay() ? [] : pinnedFor(identity.key)).map(
    (entry) =>
      buildConfig({ ...params, examples: [] }, identity, { pinned: entry }),
  );
  await runConfiguredProperty(property, replays);
  if (!pinsOnly()) await runConfiguredProperty(search, [generated]);
};

/** Run only registry seeds for bugs already fixed, without a fresh generated pass. */
export const assertPinnedProperty = async <Ts extends Drawn>(
  property: fc.Property<Ts>,
  { id, ...params }: PropertyParameters<Ts>,
): Promise<void> => {
  const identity = identifyProperty(id);
  const pinned = pinnedFor(identity.key);
  if (pinned.length === 0)
    throw new Error(
      `No fixed regression seeds registered for ${String(identity.key)}`,
    );
  await runConfiguredProperty(
    property,
    pinned.map((entry) =>
      buildConfig({ ...params, examples: [] }, identity, {
        pinned: entry,
        numRuns: 1,
      }),
    ),
  );
};

/**
 * `property` replayed along `config`'s path, running no more than its planned
 * cases. fast-check ignores `numRuns` once a path is deeper than its first
 * step: after the case the path names, it runs every remaining shrink sibling
 * of the last step, so a pinned case that now passes would replay dozens of
 * neighbours it never recorded. The walk ends once the planned cases ran; a
 * case that fails still shrinks as fast-check would.
 */
const plannedCasesOnly = <Ts>(
  property: fc.Property<Ts>,
  config: fc.Parameters<Ts>,
): fc.Property<Ts> => {
  if (config.path === undefined || !config.path.includes(":")) return property;
  const planned = config.numRuns ?? FAST_CHECK_DEFAULT_NUM_RUNS;
  let ran = 0;
  let failed = false;
  return {
    generate: (mrng, runId) => property.generate(mrng, runId),
    *shrink(value) {
      for (const smaller of property.shrink(value)) {
        if (!failed && ran >= planned) return;
        yield smaller;
      }
    },
    run: async (value, context) => {
      const outcome = await property.run(value, context);
      if (outcome instanceof fc.PreconditionFailure) return outcome;
      ran += 1;
      if (outcome !== null) failed = true;
      return outcome;
    },
  };
};

const runConfiguredProperty = async <Ts>(
  property: fc.Property<Ts>,
  configs: readonly fc.Parameters<Ts>[],
): Promise<void> => {
  // Configurations are built before the first run; each limit counts from its own start.
  for (const config of configs) {
    reportFuzzHealth({ status: "started", completed: 0 });
    const planned = plannedCasesOnly(property, config);
    const budgeted = budgetedConfigs.get(config);
    if (budgeted === undefined) {
      await fc.assert(planned, config);
      continue;
    }
    // fast-check's own limit reads a clock fake timers may move; the wrapper
    // keeps the budget on the real one.
    await fc.assert(
      shrinkBounded(planned, budgeted.budget),
      budgeted.withoutLimit,
    );
  }
};
