#!/usr/bin/env bun

import { Result, TaggedError } from "better-result";
import { createHash } from "node:crypto";
import {
  appendFileSync,
  existsSync,
  readdirSync,
  readFileSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import type {
  FailureMarker,
  FailureRecord,
} from "../test/consumer-scenarios/support/failure-fingerprints";
import { failureMarker } from "../test/consumer-scenarios/support/failure-fingerprints";
import { withSignature } from "../test/consumer-scenarios/support/root-cause";
import {
  CONSUMER_SCENARIO_REPLAY_INPUTS,
  consumerScenarioReplay,
} from "./consumer-scenario-args";
import { extractFailureMarkers } from "./failure-fingerprints";
import { normalizeFailureMessage } from "./fuzz-failure-class";
import {
  AWAITING_TITLE,
  type AwaitingFamily,
  type ClosedIssueDisposition,
  fileClasses,
  type Issue,
  type IssueStore,
  type JudgedFinding,
  NEW_ISSUE_BRAKE,
  QUIET_LABEL,
} from "./fuzz-issue-classes";
import { gh, GH_RETRY } from "./lib/gh";
import { escapeRegExp, shellQuote } from "./lib/shell-quote";
import {
  type PlaywrightFailure,
  playwrightFailures,
  type PlaywrightPaths,
} from "./playwright-failures";

export const LABEL = {
  name: "fuzz-failure",
  color: "b60205",
  description: "A failure a fuzz run found, one issue per invariant class",
};

export const TITLE_PREFIX = "Fuzz failure";
export const TITLE_FORMAT = `${TITLE_PREFIX} [<signature>]: <test>: <failure>`;

/** Clean scheduled runs in every lane after which a signature issue counts as quiet; it never closes on its own. */
export const AUTO_CLOSE_CLEAN_RUNS = 7;
export const MAX_LISTED_SEEDS = 100;

export const RUN_TRIGGER = {
  scheduled: "scheduled",
  manual: "manual",
  mergeGroup: "merge-group",
} as const;
export type RunTrigger = (typeof RUN_TRIGGER)[keyof typeof RUN_TRIGGER];

/**
 * How the fuzz job ended. Only a successful run counts as clean for the
 * classes it did not see; a cancelled one stopped before it checked
 * everything, and a failed one without findings broke before it checked
 * anything.
 */
export const RUN_RESULT = {
  success: "success",
  failure: "failure",
  cancelled: "cancelled",
} as const;
type RunResult = (typeof RUN_RESULT)[keyof typeof RUN_RESULT];

const LANE = /^[a-z0-9][a-z0-9-]*$/u;
const SIGNATURE = /^[0-9a-f]{16}$/u;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

/** A failure record read from disk, or null when it is not one. */
export const parseFailureRecord = (value: unknown): FailureRecord | null => {
  if (!isRecord(value) || value["version"] !== 1 || !isRecord(value["marker"]))
    return null;
  let marker: FailureMarker | undefined;
  try {
    [marker] = extractFailureMarkers(
      `FOLIO_FAILURE ${JSON.stringify(value["marker"])}`,
    );
  } catch {
    return null;
  }
  const replays = value["replays"];
  if (
    marker === undefined ||
    !Array.isArray(replays) ||
    replays.length === 0 ||
    !replays.every(
      (replay) => typeof replay === "string" && !replay.includes("\n"),
    ) ||
    typeof value["error"] !== "string"
  ) {
    return null;
  }
  const shrink = value["shrink"];
  return {
    version: 1,
    marker,
    replays: replays as string[],
    error: value["error"],
    ...(value["flow"] === undefined ? {} : { flow: value["flow"] }),
    ...(isRecord(shrink) &&
    typeof shrink["steps"] === "number" &&
    typeof shrink["from"] === "number" &&
    typeof shrink["attempts"] === "number"
      ? {
          shrink: {
            steps: shrink["steps"],
            from: shrink["from"],
            attempts: shrink["attempts"],
          },
        }
      : {}),
  };
};

/** One fingerprint's failures from a run: the most useful record and every seed. */
export type Finding = {
  record: FailureRecord;
  seeds: number[];
  records: FailureRecord[];
};

const stepsOf = (record: FailureRecord): number =>
  record.shrink?.steps ?? Number.POSITIVE_INFINITY;

/**
 * Group records and bare markers by fingerprint. A record beats a bare
 * marker, and a shorter minimized flow beats a longer one.
 */
export const collectFindings = (
  records: readonly FailureRecord[],
  markers: readonly FailureMarker[],
): Finding[] => {
  const findings = new Map<string, Finding>();
  const add = (record: FailureRecord, bare: boolean): void => {
    const { fingerprint, seed } = record.marker;
    const found = findings.get(fingerprint);
    if (found === undefined) {
      findings.set(fingerprint, { record, seeds: [seed], records: [record] });
      return;
    }
    if (!found.seeds.includes(seed)) found.seeds.push(seed);
    const existingIndex = found.records.findIndex(
      ({ marker }) =>
        marker.seed === seed && marker.path === record.marker.path,
    );
    if (existingIndex < 0) found.records.push(record);
    else {
      const existing = found.records.at(existingIndex);
      if (
        existing !== undefined &&
        !bare &&
        stepsOf(record) < stepsOf(existing)
      ) {
        found.records[existingIndex] = record;
      }
    }
    if (!bare && stepsOf(record) < stepsOf(found.record)) found.record = record;
  };
  for (const record of records) add(record, false);
  for (const marker of markers) {
    add(
      { version: 1, marker, replays: [marker.repro], error: marker.assertion },
      true,
    );
  }
  return [...findings.values()];
};

export type Context = {
  runUrl: string | null;
  sha: string | null;
  source: string;
  date: string;
  lane: string;
  trigger: RunTrigger;
};

const runTriggerOf = (value: string): RunTrigger | undefined =>
  Object.values(RUN_TRIGGER).find((trigger) => trigger === value);
const runResultOf = (value: string): RunResult | undefined =>
  Object.values(RUN_RESULT).find((result) => result === value);

class UsageError extends TaggedError("UsageError")<{ message: string }> {}

const parseArgs = (argv: readonly string[]) => {
  const options = {
    logs: [] as string[],
    records: [] as string[],
    runUrl: null as string | null,
    sha: null as string | null,
    source: "a fuzz run",
    dryRun: false,
    untrackedOutput: null as string | null,
    result: null as RunResult | null,
    lane: null as string | null,
    trigger: null as RunTrigger | null,
    artifactRoot: null as string | null,
    logPattern: "**/*.log",
    playwrightRootDir: ".",
  };
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    const value = (): string => argv[++index] ?? "";
    if (arg === "--log") options.logs.push(value());
    else if (arg === "--records") options.records.push(value());
    else if (arg === "--run-url") options.runUrl = value() || null;
    else if (arg === "--sha") options.sha = value() || null;
    else if (arg === "--source") options.source = value() || options.source;
    else if (arg === "--artifact-root") options.artifactRoot = value();
    else if (arg === "--log-pattern") options.logPattern = value();
    else if (arg === "--playwright-root-dir")
      options.playwrightRootDir = value() || ".";
    else if (arg === "--dry-run") options.dryRun = true;
    else if (arg === "--untracked-output")
      options.untrackedOutput = value() || null;
    else if (arg === "--lane") {
      const lane = value();
      if (!LANE.test(lane))
        throw new UsageError({ message: `Invalid --lane ${lane}` });
      options.lane = lane;
    } else if (arg === "--result") {
      const result = value();
      options.result = runResultOf(result) ?? null;
      if (options.result === null)
        throw new UsageError({ message: `Invalid --result ${result}` });
    } else if (arg === "--trigger") {
      const trigger = value();
      options.trigger = runTriggerOf(trigger) ?? null;
      if (options.trigger === null) {
        throw new UsageError({ message: `Invalid --trigger ${trigger}` });
      }
    } else throw new UsageError({ message: `Unknown argument ${String(arg)}` });
  }
  const { lane, result, trigger } = options;
  if (lane === null || result === null || trigger === null) {
    throw new UsageError({
      message: "--lane, --result and --trigger are required",
    });
  }
  return { ...options, lane, result, trigger };
};

const readRecords = (dir: string): FailureRecord[] => {
  if (!existsSync(dir)) return [];
  return readdirSync(dir, { recursive: true })
    .map(String)
    .filter((file) => file.endsWith(".json"))
    .flatMap((file) => {
      try {
        const record = parseFailureRecord(
          JSON.parse(readFileSync(path.join(dir, file), "utf8")),
        );
        return record === null ? [] : [record];
      } catch {
        return [];
      }
    });
};

const writeBody = (body: string): string => {
  const file = path.join(tmpdir(), `fuzz-failure-${String(process.pid)}.md`);
  writeFileSync(file, body);
  return file;
};

class IssueResponseError extends TaggedError("IssueResponseError")<{
  message: string;
}> {}

/** GitHub's close reasons (REST `state_reason`, GraphQL `stateReason`) a closed issue can carry. */
const CLOSE_REASONS = {
  completed: { type: "fixed" },
  not_planned: { type: "superseded" },
  duplicate: { type: "duplicate" },
} as const satisfies Record<string, ClosedIssueDisposition>;
export type CloseReason = keyof typeof CLOSE_REASONS;

const isCloseReason = (reason: string): reason is CloseReason =>
  Object.hasOwn(CLOSE_REASONS, reason);

/** A closed issue's disposition; a close reason this reporter does not know fails. */
const closedIssueDisposition = (
  stateReason: unknown,
): ClosedIssueDisposition => {
  // Issues closed before GitHub recorded close reasons carry none: they were closed as done.
  if (stateReason === null || stateReason === undefined || stateReason === "") {
    return CLOSE_REASONS.completed;
  }
  const reason =
    typeof stateReason === "string" ? stateReason.toLowerCase() : null;
  if (reason === null || !isCloseReason(reason)) {
    throw new IssueResponseError({
      message: `Unknown close reason ${JSON.stringify(stateReason)} on a closed issue`,
    });
  }
  return CLOSE_REASONS[reason];
};

/** Reject malformed API responses before they can affect matching or writes. */
export const parseIssueResponse = (value: unknown): Issue => {
  if (!isRecord(value))
    throw new IssueResponseError({ message: "Invalid GitHub issue response" });
  const number = value["number"];
  const title = value["title"];
  const body = value["body"];
  const state =
    typeof value["state"] === "string" ? value["state"].toLowerCase() : null;
  const createdAt = value["created_at"] ?? value["createdAt"];
  const closedAt = value["closed_at"] ?? value["closedAt"] ?? null;
  const stateReason = value["state_reason"] ?? value["stateReason"] ?? null;
  if (
    typeof number !== "number" ||
    !Number.isSafeInteger(number) ||
    number <= 0 ||
    typeof title !== "string" ||
    (body !== null && typeof body !== "string") ||
    (state !== "open" && state !== "closed") ||
    typeof createdAt !== "string" ||
    Number.isNaN(Date.parse(createdAt)) ||
    (closedAt !== null && typeof closedAt !== "string")
  )
    throw new IssueResponseError({ message: "Invalid GitHub issue fields" });
  if (state === "open")
    return { number, title, body, createdAt, state, closedAt: null };
  return {
    number,
    title,
    body,
    createdAt,
    state,
    closedAt,
    disposition: closedIssueDisposition(stateReason),
  };
};

/** The bodies of an issue's comments, from paginated GitHub responses. */
export const parseCommentPages = (pages: unknown): string[] => {
  if (!Array.isArray(pages) || !pages.every(Array.isArray)) {
    throw new IssueResponseError({ message: "Invalid GitHub comment pages" });
  }
  return pages.flat().map((comment: unknown) => {
    if (!isRecord(comment) || typeof comment["body"] !== "string") {
      throw new IssueResponseError({
        message: "Invalid GitHub comment fields",
      });
    }
    return comment["body"];
  });
};

/** Validate paginated GitHub responses before selecting an issue to update. */
export const parseIssuePages = (pages: unknown): Issue[] => {
  if (!Array.isArray(pages) || !pages.every(Array.isArray)) {
    throw new IssueResponseError({ message: "Invalid GitHub issue pages" });
  }
  return pages.flat().map(parseIssueResponse);
};

/** The issue a finding was filed to, as `#<number>`. */
export type Filed = { fingerprint: string; issue: string };

export type IssueContent = { title: string; body: string };

type SignatureIssueStore = Pick<IssueStore, "list" | "create"> & {
  edit: (number: number, content: IssueContent) => Promise<void>;
  reopen: (number: number) => Promise<void>;
  close: (number: number, reason: CloseReason) => Promise<void>;
  closingCommit?: (number: number) => Promise<string | null>;
};

const PAGE_SIZE = 100;

/**
 * Two calls, so each retries what it safely can: a reopen is idempotent, a
 * comment would post twice on a blind retry.
 */
export const reopenWithComment = async (
  number: number,
  comment: string,
): Promise<void> => {
  await gh(["issue", "reopen", String(number)]);
  await gh(["issue", "comment", String(number), "--body", comment], {
    retry: GH_RETRY.rateLimitOnly,
  });
};

export type Label = { name: string; color: string; description: string };
export const createLabel = async ({
  name,
  color,
  description,
}: Label): Promise<void> => {
  await gh([
    "label",
    "create",
    name,
    "--color",
    color,
    "--description",
    description,
    "--force",
  ]);
};

const ghPages = async (endpoint: string): Promise<unknown[]> => {
  const pages: unknown[] = [];
  for (let page = 1; ; page += 1) {
    const separator = endpoint.includes("?") ? "&" : "?";
    const response: unknown = JSON.parse(
      // oxlint-disable-next-line no-await-in-loop -- pages follow each other
      await gh([
        "api",
        `${endpoint}${separator}per_page=${PAGE_SIZE}&page=${page}`,
      ]),
    );
    pages.push(response);
    if (!Array.isArray(response) || response.length < PAGE_SIZE) return pages;
  }
};

/** The commit attached to the latest close event, or null for a manual close. */
export const parseClosingCommitPages = (pages: unknown): string | null => {
  if (!Array.isArray(pages) || !pages.every(Array.isArray)) {
    throw new IssueResponseError({
      message: "Invalid GitHub issue event pages",
    });
  }
  const closing = pages
    .flat()
    .findLast(
      (event: unknown) => isRecord(event) && event["event"] === "closed",
    );
  if (!isRecord(closing)) return null;
  const commit = closing["commit_id"];
  if (commit === null || commit === undefined) return null;
  if (typeof commit !== "string" || !/^[0-9a-f]{40}$/iu.test(commit)) {
    throw new IssueResponseError({ message: "Invalid GitHub closing commit" });
  }
  return commit;
};

export const githubIssueStore = (label: Label = LABEL) =>
  ({
    list: async () =>
      parseIssuePages(
        await ghPages(
          `repos/{owner}/{repo}/issues?state=all&labels=${label.name}`,
        ),
      ),
    create: async (title, body) => {
      await createLabel(label);
      const url = (
        await gh(
          [
            "issue",
            "create",
            "--title",
            title,
            "--label",
            label.name,
            "--body-file",
            writeBody(body),
          ],
          { retry: GH_RETRY.rateLimitOnly },
        )
      ).trim();
      return parseIssueResponse(
        JSON.parse(
          await gh([
            "issue",
            "view",
            url,
            "--json",
            "number,title,state,body,createdAt,closedAt,stateReason",
          ]),
        ),
      );
    },
    edit: async (number, { title, body }) => {
      await gh([
        "issue",
        "edit",
        String(number),
        "--title",
        title,
        "--body-file",
        writeBody(body),
      ]);
    },
    reopen: async (number) => {
      await gh(["issue", "reopen", String(number)]);
    },
    close: async (number, reason) => {
      await gh([
        "api",
        "-X",
        "PATCH",
        `repos/{owner}/{repo}/issues/${number}`,
        "-f",
        "state=closed",
        "-f",
        `state_reason=${reason}`,
      ]);
    },
    closingCommit: async (number) =>
      parseClosingCommitPages(
        await ghPages(`repos/{owner}/{repo}/issues/${number}/events`),
      ),
    comments: async (number: number) =>
      parseCommentPages(
        await ghPages(`repos/{owner}/{repo}/issues/${number}/comments`),
      ),
  }) satisfies SignatureIssueStore & {
    comments: (number: number) => Promise<string[]>;
  };

export const githubClassIssueStore = (): IssueStore => {
  const issues = githubIssueStore();
  return {
    list: issues.list,
    create: issues.create,
    edit: async (number, body) => {
      await gh([
        "issue",
        "edit",
        String(number),
        "--body-file",
        writeBody(body),
      ]);
    },
    reopen: reopenWithComment,
    closingCommit: issues.closingCommit,
    label: async (number, name, present) => {
      if (present) await createLabel(QUIET_LABEL);
      await gh([
        "issue",
        "edit",
        String(number),
        present ? "--add-label" : "--remove-label",
        name,
      ]);
    },
  };
};

/** The families past the brake, for the workflow run's summary. */
export const awaitingSummary = (families: readonly AwaitingFamily[]): string =>
  [
    `### Fuzz families awaiting an issue (${families.length})`,
    "",
    `New issues reached the brake of ${NEW_ISSUE_BRAKE} a day; these families are listed on the standing issue "${AWAITING_TITLE}" until a later run opens theirs.`,
    "",
    ...families.map(
      ({ title, fingerprints }) => `- ${title} (${fingerprints.join(", ")})`,
    ),
    "",
  ].join("\n");

/** Append to the job summary in Actions, else print. */
export const writeSummary = (markdown: string): void => {
  const file = process.env["GITHUB_STEP_SUMMARY"];
  if (file === undefined || file === "") console.log(markdown);
  else appendFileSync(file, `${markdown}\n`);
};

const STANDING_TEXT = {
  open: "known, its issue is open",
  opened: "new, its issue was opened now",
  reopened: "failed again after a fix, its issue was reopened",
  closed: "failed again although its issue is closed",
  awaiting: "new, waits for an issue of its own",
} as const satisfies Record<JudgedFinding["standing"], string>;

/** Every finding of a failed run and where it stood, for the run's summary. */
export const findingsSummary = (findings: readonly JudgedFinding[]): string => {
  const isKnown = ({ standing }: JudgedFinding) => standing === "open";
  const lineOf = ({ fingerprint, issue, standing, isListed }: JudgedFinding) =>
    `- ${issue} \`${fingerprint}\`: ${STANDING_TEXT[standing]}${standing === "open" && !isListed ? "; this signature is new there" : ""}`;
  const known = findings.filter(isKnown);
  const others = findings.filter((finding) => !isKnown(finding));
  return [
    `### Fuzz findings: ${known.length} known, ${others.length} not`,
    "",
    ...others.map(lineOf),
    ...known.map(lineOf),
    "",
    "A run with findings is not a clean run, known or not.",
    "",
  ].join("\n");
};

class UnknownFindingsError extends TaggedError("UnknownFindingsError")<{
  message: string;
}> {}

/** A failed run passes only when an open issue tracks everything it found. */
export const requireKnown = (findings: readonly JudgedFinding[]): void => {
  const unknown = findings.filter(({ standing }) => standing !== "open");
  if (unknown.length > 0)
    throw new UnknownFindingsError({
      message: `${unknown.length} of ${findings.length} findings are not tracked by an issue that was open: ${unknown.map(({ issue, fingerprint }) => `${issue} ${fingerprint}`).join(", ")}`,
    });
};

/** The totals a runner prints last: of `node --test`, `bun test` and Playwright. */
const TOTALS_LINE =
  /^(?:ℹ cancelled 0$|Ran \d+ tests? across |\s+\d+ (?:failed|passed)\b)/mu;
const FAILING_TESTS = /^✖ failing tests:$/mu;
/** A scenario run's failures beside its tests, such as its coverage check. */
const RUNNER_FAILURE = /^✗ consumer-scenarios: (?!scenarios failed\b).*$/gmu;

/**
 * What a failed run's logs hold besides the findings read from them, which an
 * open issue therefore cannot answer for: a runner that stopped before its
 * totals, a `node --test` failure no marker recorded, a failed runner check.
 * Every `bun test` and Playwright failure is a finding already.
 */
export const unexplainedFailures = (logs: readonly string[]): string[] =>
  logs.flatMap((raw) => {
    const log = Bun.stripANSI(raw);
    const failing = log.split(FAILING_TESTS).at(1) ?? "";
    const seeds = extractFailureMarkers(log).map(({ seed }) => `seed ${seed} `);
    return [
      ...(TOTALS_LINE.test(log) ? [] : ["a runner stopped before its totals"]),
      ...failing
        .split(/^test at /mu)
        .slice(1)
        .filter(
          (section) =>
            !/^\s+(?:Error: )?Replay: /mu.test(section) &&
            !seeds.some((seed) => section.includes(seed)),
        )
        .map((section) => line(section.split("\n").at(1) ?? "", 200)),
      ...[...log.matchAll(RUNNER_FAILURE)].map(([text]) => line(text, 200)),
    ];
  });

class MissingFailuresError extends TaggedError("MissingFailuresError")<{
  message: string;
}> {}

export const requireFindings = (findings: readonly Finding[]): void => {
  if (findings.length === 0) {
    throw new MissingFailuresError({
      message:
        "Failed fuzz/flow run contained 0 FOLIO_FAILURE fingerprints; check the failure artifact and marker producer",
    });
  }
};

/**
 * What a failed scheduled run with no failure markers and no failed test files:
 * it broke before it checked anything, so a finding-shaped issue is the only
 * trace it can leave.
 * One class per lane, so the same breakage updates one issue night after night.
 */
export const brokenRunFindings = (
  lane: string,
  runUrl: string | null,
): Finding[] => {
  const marker = failureMarker({
    test: `fuzz lane ${lane}`,
    seed: 0,
    repro: `gh run view --log-failed ${runUrl ?? "<the failed run>"}`,
    failure: new Error("The run failed without checking anything"),
  });
  // Each lane's breakage is its own bucket: the lane is what broke.
  const cause =
    marker.cause === undefined
      ? undefined
      : withSignature({
          ops: marker.cause.ops,
          invariant: marker.cause.invariant,
          delta: marker.cause.delta,
          subsystem: `fuzz-lane/${lane}`,
        });
  return collectFindings(
    [],
    [cause === undefined ? marker : { ...marker, cause }],
  );
};

/** A test Bun reported failed (`(fail) <title>`), with no FOLIO_FAILURE marker of its own. */
export type PlainFailure = {
  /** Repo-relative test file, or null when the log does not say. */
  file: string | null;
  title: string;
  message: string;
};

const STARTING_LINE = /^(\S+): starting \d+ files: (.+)$/u;
const GROUP_LINE = /^::group::(.+):$/u;
const ERROR_ANNOTATION = /^::error file=([^,]+),.*?title=(.*?)::(.*)$/u;
const RESULT_LINE = /^\((pass|fail|skip|todo)\) (.+?)(?: \[[\d.]+m?s\])?$/u;
// A repo test file, not a frame of a dependency Bun also annotates.
const TEST_FILE =
  /^(?!\.\.?\/)(?!.*node_modules\/).+\.(?:test|spec)\.[cm]?[jt]sx?$/u;

const annotationText = (value: string): string =>
  value.replaceAll(/%(0D|0A|3A|2C|25)/gu, (_, code: string) =>
    String.fromCodePoint(Number.parseInt(code, 16)),
  );

/**
 * The tests a property runner log reports failed without a FOLIO_FAILURE
 * marker of their own, by file and title. The file comes from Bun's error
 * annotation of a test file just before the `(fail)` line, else from the file
 * group around it and the package whose batch listed that file. A test that
 * logged a marker before its `(fail)` line is filed by that marker, and the
 * summary Bun repeats after a batch adds nothing.
 */
export const plainFailures = (log: string): PlainFailure[] => {
  const packagesOf = new Map<string, Set<string>>();
  let group: string | undefined;
  let ambiguous = false;
  let annotation: { file: string; message: string } | undefined;
  let marked = false;
  const markedTitles = new Set<string>();
  const found: PlainFailure[] = [];
  for (const raw of log.split(/\r?\n/u)) {
    const text = raw.trimEnd();
    const starting = STARTING_LINE.exec(text);
    if (starting !== null) {
      const [, directory = "", files = ""] = starting;
      for (const file of files.split(", ")) {
        const owners = packagesOf.get(file) ?? new Set<string>();
        owners.add(directory);
        packagesOf.set(file, owners);
      }
      continue;
    }
    const grouped = GROUP_LINE.exec(text);
    if (grouped !== null) {
      // Two concurrent batch workers can interleave `::group::` lines in one
      // log. When a second group opens before the first closes, a bare `(fail)`
      // line without an error annotation cannot be attributed safely.
      if (group !== undefined || ambiguous) {
        group = undefined;
        ambiguous = true;
      } else group = grouped[1];
      annotation = undefined;
      marked = false;
      continue;
    }
    if (text === "::endgroup::") {
      group = undefined;
      ambiguous = false;
      annotation = undefined;
      marked = false;
      continue;
    }
    if (text.startsWith("FOLIO_FAILURE ")) {
      marked = true;
      continue;
    }
    const annotated = ERROR_ANNOTATION.exec(text);
    if (annotated !== null) {
      const [, file = "", title = "", message = ""] = annotated;
      if (!TEST_FILE.test(file)) continue;
      annotation = {
        file,
        message: `${annotationText(title)}\n${annotationText(message)}`,
      };
      continue;
    }
    const result = RESULT_LINE.exec(text);
    if (result === null) continue;
    const [, status, title = ""] = result;
    if (status === "fail" && marked) markedTitles.add(title);
    else if (status === "fail") {
      const owners = group === undefined ? undefined : packagesOf.get(group);
      const [owner] = owners?.size === 1 ? owners : [];
      const file =
        annotation?.file ??
        (owner === undefined || group === undefined
          ? null
          : path.posix.join(owner, group));
      found.push({
        file,
        title,
        message: annotation?.message ?? `${title} failed`,
      });
    }
    annotation = undefined;
    marked = false;
  }
  const located = new Set(
    found.flatMap(({ file, title }) => (file === null ? [] : [title])),
  );
  const seen = new Set<string>();
  return found.filter(({ file, title }) => {
    if (markedTitles.has(title)) return false;
    if (file === null && located.has(title)) return false;
    const key = `${file ?? ""}\0${title}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
};

/**
 * Each test that failed without a marker is a finding of its own, named by
 * its file and title: it still checked something, so it is never filed as a
 * run that checked nothing.
 */
export const plainFailureFindings = (
  failures: readonly PlainFailure[],
  runUrl: string | null,
): Finding[] => {
  const markers: FailureMarker[] = [];
  for (const { file, title, message } of failures) {
    const test = `${file ?? "unknown file"}::${title}`;
    const marker = failureMarker({
      test,
      seed: 0,
      repro:
        file === null
          ? `gh run view --log-failed ${runUrl ?? "<the failed run>"}`
          : `bun test ${shellQuote(file)} -t ${shellQuote(escapeRegExp(title))}`,
      failure: new Error(message),
    });
    // The test is what failed: one class per test, never the lane's.
    if (marker.cause !== undefined)
      marker.cause = withSignature({
        ops: marker.cause.ops,
        invariant: marker.cause.invariant,
        delta: marker.cause.delta,
        subsystem: test,
      });
    markers.push(marker);
  }
  return collectFindings([], markers);
};

/**
 * The Playwright failures in `log` that no FOLIO_FAILURE marker files: a
 * marker's replay names the spec that logged it, and that spec's failure is
 * the marker's to file.
 */
export const unmarkedPlaywrightFailures = (
  log: string,
  paths: PlaywrightPaths,
): PlaywrightFailure[] => {
  const replays = extractFailureMarkers(log).map(({ repro }) => repro);
  return playwrightFailures(log, paths).filter(
    ({ file }) => !replays.some((replay) => replay.includes(file)),
  );
};

/**
 * Each test a Playwright report lists as failed is a finding of its own, named
 * by its spec file, project and title, and replayed by its project and
 * location. The location's line is left out of its name, so an edit above the
 * test keeps its issue.
 */
export const playwrightFailureFindings = (
  failures: readonly PlaywrightFailure[],
  { rootDir }: Pick<PlaywrightPaths, "rootDir">,
): Finding[] => {
  const markers: FailureMarker[] = [];
  for (const { file, project, title, line, message } of failures) {
    const test = `${file}::${project === null ? "" : `[${project}] › `}${title}`;
    const replay = [
      "bunx playwright test",
      ...(rootDir === "." ? [] : [`--config=${shellQuote(rootDir)}`]),
      ...(project === null ? [] : [`--project=${shellQuote(project)}`]),
      shellQuote(`${file}:${line}`),
    ].join(" ");
    const marker = failureMarker({
      test,
      seed: 0,
      repro: replay,
      failure: new Error(message),
    });
    // The test is what failed: one class per test, never the lane's.
    if (marker.cause !== undefined)
      marker.cause = withSignature({
        ops: marker.cause.ops,
        invariant: marker.cause.invariant,
        delta: marker.cause.delta,
        subsystem: test,
      });
    markers.push(marker);
  }
  return collectFindings([], markers);
};

// Bound free text so it cannot displace the complete replay from GitHub's body limit.
const FIELD_LIMIT = 4_000;
const field = (value: string, limit = FIELD_LIMIT): string => {
  if (value.length <= limit) return value;
  let kept = Math.max(0, limit - 24);
  while (true) {
    const marker = `… (${value.length - kept} more characters)`;
    const next = Math.max(0, limit - marker.length);
    if (next === kept) return `${value.slice(0, kept)}${marker}`;
    kept = next;
  }
};
const line = (value: string, limit = FIELD_LIMIT): string =>
  field(value, limit).replaceAll(/\s+/gu, " ").trim();
const code = (value: string, limit = FIELD_LIMIT): string => {
  const bounded = field(value, limit);
  const fence = "`".repeat(
    Math.max(
      3,
      ...[...bounded.matchAll(/`+/gu)].map(([run]) => run.length + 1),
    ),
  );
  return `${fence}\n${bounded}\n${fence}`;
};

/** JSON strings keep label text on one line; escaped pipes keep table cells structural. */
const inlineText = (value: string, limit = FIELD_LIMIT): string =>
  JSON.stringify(field(value, limit)).replaceAll("|", "\\u007c");

const parseInlineText = (
  value: string,
  limit = FIELD_LIMIT,
): string | undefined => {
  let parsed: unknown;
  try {
    parsed = JSON.parse(value);
  } catch {
    return undefined;
  }
  return typeof parsed === "string" && inlineText(parsed, limit) === value
    ? parsed
    : undefined;
};

const parseLegacyField = (
  value: string,
  limit = FIELD_LIMIT,
): string | undefined => {
  // Remove this read-only path once no open fuzz-failure issue has a legacy body.
  return line(value, limit) === value ? value : undefined;
};

export type Signature = { id: string; test: string; failure: string };

const legacySignatureFailure = (assertion: string): string => {
  if (/^Missing numbering format for displayed label/u.test(assertion))
    return "Missing numbering format for displayed label";
  if (/listLevel is .*expected/u.test(assertion)) return "listLevel mismatch";
  if (/\[directTracked\]/u.test(assertion))
    return "accepted tracked batches differ from direct batches";
  if (/\[rejectAll\]/u.test(assertion))
    return "rejected tracked batches differ from fixture";
  if (/\[batchSequential\]/u.test(assertion))
    return "batch differs from sequential operations";
  if (/\[readerStability\]/u.test(assertion))
    return "content reads differ after save";
  if (/\[saveIdempotent\]/u.test(assertion))
    return "saving reopened package changes XML";
  if (/^block texts differ/u.test(assertion)) return "block texts differ";
  return normalizeFailureMessage(assertion);
};

export const signatureOf = ({
  test,
  assertion,
}: Pick<FailureMarker, "test" | "assertion">) => {
  const failure = legacySignatureFailure(assertion);
  const id = createHash("sha256")
    .update(`${test}\0${failure}`)
    .digest("hex")
    .slice(0, 16);
  return { id, test, failure } satisfies Signature;
};

type LaneRow = { lane: string; lastRun: string; cleanRuns: number };
type Repro = { seed: number; command: string; flowPath?: string };

export type SignatureState = {
  signature: Signature;
  occurrences: number;
  seeds: number[];
  lastSeen: { lane: string; run: string };
  lanes: LaneRow[];
  assertion: string;
  repro: Repro;
};

const ISSUE_BODY_LIMIT = 65_535;
const ISSUE_BODY_FORMAT_MARKER = "<!-- fuzz-issue-format: 2 -->";
const LANE_TABLE_HEADER = [
  "| Lane | Last run | Clean scheduled runs |",
  "| --- | --- | --- |",
];

type ShellWord = { raw: string; value: string };

/** Decode the shell syntax emitted by scenario replay commands. */
export const shellWords = (command: string): ShellWord[] | null => {
  const words: ShellWord[] = [];
  let index = 0;
  while (index < command.length) {
    while (command[index] === " " || command[index] === "\t") index += 1;
    if (index === command.length) break;
    const start = index;
    let value = "";
    while (
      index < command.length &&
      command[index] !== " " &&
      command[index] !== "\t"
    ) {
      const character = command[index] ?? "";
      if (character === "'") {
        const end = command.indexOf("'", index + 1);
        if (end === -1) return null;
        value += command.slice(index + 1, end);
        index = end + 1;
        continue;
      }
      if (character === '"') {
        index += 1;
        let closed = false;
        while (index < command.length) {
          const quoted = command[index] ?? "";
          if (quoted === '"') {
            index += 1;
            closed = true;
            break;
          }
          if (quoted === "`" || quoted === "$" || quoted === "\n") return null;
          if (quoted !== "\\") {
            value += quoted;
            index += 1;
            continue;
          }
          const escaped = command[index + 1];
          if (escaped === undefined) return null;
          if (
            escaped === "$" ||
            escaped === "`" ||
            escaped === '"' ||
            escaped === "\\"
          ) {
            value += escaped;
          } else if (escaped !== "\n") {
            value += `\\${escaped}`;
          }
          index += 2;
        }
        if (!closed) return null;
        continue;
      }
      if (character === "\\") {
        const escaped = command[index + 1];
        if (escaped === undefined) return null;
        if (escaped !== "\n") value += escaped;
        index += 2;
        continue;
      }
      if (character === "\n" || /[;|&<>()`$]/u.test(character)) return null;
      value += character;
      index += 1;
    }
    words.push({ raw: command.slice(start, index), value });
  }
  return words;
};

/** Convert old environment-prefixed scenario replays before they reach public issue text. */
export const cliRepro = (command: string): string => {
  const words = shellWords(command);
  if (words === null) return command;
  const inputs: Record<string, string> = {};
  let index = 0;
  while (index < words.length) {
    const word = words[index];
    const assignment = /^(FOLIO_SCENARIO_[A-Z_]+)=(.*)$/su.exec(
      word?.value ?? "",
    );
    if (assignment === null) break;
    const [, name = "", value = ""] = assignment;
    const flag = CONSUMER_SCENARIO_REPLAY_INPUTS.find(
      ({ env }) => env === name,
    )?.flag;
    if (flag === undefined) break;
    const option = flag
      .slice(2)
      .replaceAll(/-([a-z])/gu, (_, letter: string) => letter.toUpperCase());
    inputs[option] = value;
    index += 1;
  }
  if (Object.keys(inputs).length === 0) return command;
  if (
    words[index]?.value !== "bun" ||
    words[index + 1]?.value !== "scripts/consumer-scenarios.ts"
  ) {
    return command;
  }
  const suffix = words.slice(index + 2);
  const flags: string[] = [];
  for (let suffixIndex = 0; suffixIndex < suffix.length; suffixIndex += 1) {
    const word = suffix[suffixIndex];
    if (word?.value === "--") {
      flags.push(...suffix.slice(suffixIndex).map(({ raw }) => raw));
      break;
    }
    const replayInput = CONSUMER_SCENARIO_REPLAY_INPUTS.find(
      ({ flag }) => flag === word?.value,
    );
    if (replayInput === undefined) {
      flags.push(word?.raw ?? "");
      continue;
    }
    const value = suffix[suffixIndex + 1];
    if (value === undefined) return command;
    const option = replayInput.flag
      .slice(2)
      .replaceAll(/-([a-z])/gu, (_, letter: string) => letter.toUpperCase());
    inputs[option] = value.value;
    suffixIndex += 1;
  }
  return consumerScenarioReplay({ inputs, flags: [flags.join(" ")] });
};

const flowArtifactReplay = (
  command: string,
  seed: number,
  artifact: string,
): string => {
  const replay = cliRepro(command);
  const substituted = replay.replace(
    /(--flow\s+)(?:'(?:'\\''|[^'])*'|"(?:\\.|[^"])*"|\S+)/u,
    `$1'${artifact}'`,
  );
  return substituted === replay
    ? consumerScenarioReplay({ inputs: { seed: String(seed), flow: artifact } })
    : substituted;
};

/** A complete fenced repro; this boundary deliberately has no length parameter. */
const wholeRepro = ({ seed, command }: Repro): string =>
  `Latest repro (seed ${seed}):\n${code(cliRepro(command), Number.POSITIVE_INFINITY)}`;

export const renderSignatureIssue = (state: SignatureState): IssueContent => {
  const { signature } = state;
  const title = `${TITLE_PREFIX} [${signature.id}]: ${line(signature.test, 200)}: ${line(signature.failure, 200)}`;
  const prefix = [
    ISSUE_BODY_FORMAT_MARKER,
    `Signature: ${signature.id}`,
    `Test: ${inlineText(signature.test)}`,
    `Failure: ${inlineText(signature.failure)}`,
    `Occurrences: ${state.occurrences}`,
    `Seeds: ${state.seeds.join(", ")}`,
    `Last seen: ${state.lastSeen.lane} ${inlineText(state.lastSeen.run, 500)}`,
    "",
    ...LANE_TABLE_HEADER,
    ...state.lanes.map(
      ({ lane, lastRun, cleanRuns }) =>
        `| ${lane} | ${inlineText(lastRun, 500)} | ${cleanRuns} |`,
    ),
    "",
    `Counts as quiet after ${AUTO_CLOSE_CLEAN_RUNS} consecutive clean scheduled runs in every lane; closes only through a fix that pins its counterexample.`,
    "",
  ];
  let repro = wholeRepro(state.repro);
  const availableForAssertion =
    ISSUE_BODY_LIMIT - prefix.join("\n").length - repro.length - 24;
  let assertion = code(
    field(
      state.assertion,
      Math.max(0, Math.min(FIELD_LIMIT, availableForAssertion)),
    ),
  );
  let body = [...prefix, `Latest assertion:\n${assertion}`, "", repro].join(
    "\n",
  );
  if (body.length > ISSUE_BODY_LIMIT) {
    const artifact =
      state.repro.flowPath ??
      `findings/${signature.id}-${state.repro.seed}.flow.json`;
    repro = [
      `Flow artifact: ${artifact}`,
      wholeRepro({
        seed: state.repro.seed,
        command: flowArtifactReplay(
          state.repro.command,
          state.repro.seed,
          artifact,
        ),
      }),
    ].join("\n");
    const fallbackAvailable =
      ISSUE_BODY_LIMIT - prefix.join("\n").length - repro.length - 24;
    assertion = code(
      field(
        state.assertion,
        Math.max(0, Math.min(FIELD_LIMIT, fallbackAvailable)),
      ),
    );
    body = [...prefix, `Latest assertion:\n${assertion}`, "", repro].join("\n");
  }
  return {
    title: title.length > 240 ? `${title.slice(0, 239)}…` : title,
    body,
  };
};

class SignatureStateError extends TaggedError("SignatureStateError")<{
  message: string;
}> {}

const fieldOf = (body: string, name: string): string | undefined =>
  new RegExp(`^${name}: (.*)$`, "mu").exec(body)?.at(1);

const seedsOf = (text: string): number[] =>
  text === ""
    ? []
    : text
        .split(", ")
        .map((seed) => (/^-?\d+$/u.test(seed) ? Number(seed) : Number.NaN));

export const parseSignatureState = ({
  number,
  body,
}: Pick<Issue, "number" | "body">) => {
  const id = body === null ? undefined : fieldOf(body, "Signature");
  if (body === null || id === undefined) return null;
  const malformed = (what: string) =>
    new SignatureStateError({
      message: `Issue #${number} has a malformed ${what}`,
    });
  if (!SIGNATURE.test(id)) throw malformed("signature");
  // The writer emits the marker as the first line; a marker elsewhere is body text.
  const format =
    body.split("\n", 1)[0] === ISSUE_BODY_FORMAT_MARKER
      ? "canonical"
      : "legacy";
  const encodedTest = fieldOf(body, "Test") ?? "";
  const encodedFailure = fieldOf(body, "Failure") ?? "";
  const parseBodyField =
    format === "canonical" ? parseInlineText : parseLegacyField;
  const test = parseBodyField(encodedTest);
  const failure = parseBodyField(encodedFailure);
  const occurrences = Number(fieldOf(body, "Occurrences"));
  const seeds = seedsOf(fieldOf(body, "Seeds") ?? "");
  const lastSeen = /^Last seen: (\S+) (.*)$/mu.exec(body);
  const evidence = /^Latest assertion:\n(`{3,})\n([\s\S]*?)\n\1$/mu.exec(body);
  const assertion = evidence?.at(2);
  const repro =
    /^Latest repro \(seed (-?\d+)\):\n(`{3,})\n([\s\S]*?)\n\2$/mu.exec(
      body.slice((evidence?.index ?? 0) + (evidence?.[0].length ?? 0)),
    );
  if (test === undefined || failure === undefined) throw malformed("signature");
  if (!Number.isSafeInteger(occurrences) || occurrences < 0)
    throw malformed("occurrence count");
  if (!seeds.every(Number.isSafeInteger)) throw malformed("seed list");
  const [, seenLane, encodedSeenRun] = lastSeen ?? [];
  const seenRun =
    format === "canonical"
      ? parseInlineText(encodedSeenRun ?? "", 500)
      : parseLegacyField(encodedSeenRun ?? "", 500);
  if (seenLane === undefined || !LANE.test(seenLane) || seenRun === undefined) {
    throw malformed("last seen run");
  }
  const [, reproSeed, , command] = repro ?? [];
  if (
    assertion === undefined ||
    reproSeed === undefined ||
    command === undefined
  ) {
    throw malformed("evidence");
  }
  const tableStart = body.indexOf(LANE_TABLE_HEADER.join("\n"));
  if (tableStart < 0) throw malformed("lane table");
  const rows = body
    .slice(tableStart)
    .split("\n")
    .slice(LANE_TABLE_HEADER.length);
  const end = rows.findIndex((row) => !row.startsWith("|"));
  const lanes = rows.slice(0, end < 0 ? rows.length : end).map((row) => {
    const canonicalRow = /^\| (\S+) \| ((?:\\.|[^|])+) \| (\d+) \|$/u.exec(row);
    const legacyRow = /^\| (\S+) \| (.+) \| (\d+) \|$/u.exec(row);
    const [, lane = "", encodedLastRun = "", cleanRuns = ""] =
      (format === "canonical" ? canonicalRow : legacyRow) ?? [];
    const lastRun =
      format === "canonical"
        ? parseInlineText(encodedLastRun, 500)
        : parseLegacyField(encodedLastRun, 500);
    if (!LANE.test(lane) || lastRun === undefined)
      throw malformed("lane table");
    return { lane, lastRun, cleanRuns: Number(cleanRuns) };
  });
  return {
    signature: { id, test, failure },
    occurrences,
    seeds,
    lastSeen: { lane: seenLane, run: seenRun },
    lanes,
    assertion,
    repro: { seed: Number(reproSeed), command },
  } satisfies SignatureState;
};

export const mergeSeeds = (
  seeds: readonly number[],
  added: readonly number[],
): number[] => {
  const merged = [...seeds];
  for (const seed of added) if (!merged.includes(seed)) merged.push(seed);
  return merged.slice(-MAX_LISTED_SEEDS);
};

/** Discover selected logs without merging matrix artifacts with identical filenames. */
export const artifactInputs = (root: string, pattern = "**/*.log") => {
  const logs = [
    ...new Bun.Glob(pattern).scanSync({ cwd: root, onlyFiles: true }),
  ].map((file) => path.join(root, file));
  return {
    logs,
    records: [...new Set(logs.map((file) => path.dirname(file)))],
  };
};

/** The findings in `logs` (their FOLIO_FAILURE lines) and the record directories. */
export const readFindings = (
  logs: readonly string[],
  records: readonly string[],
): Finding[] =>
  collectFindings(
    records.flatMap(readRecords),
    logs
      .filter((log) => existsSync(log))
      .flatMap((log) => extractFailureMarkers(readFileSync(log, "utf8"))),
  );

const main = async (): Promise<void> => {
  const options = parseArgs(process.argv.slice(2));
  const artifacts =
    options.artifactRoot === null
      ? { logs: [], records: [] }
      : artifactInputs(options.artifactRoot, options.logPattern);
  const logs = [...options.logs, ...artifacts.logs];
  const findings = readFindings(logs, [
    ...options.records,
    ...artifacts.records,
  ]);
  const failed = options.result === RUN_RESULT.failure;
  if (
    failed &&
    findings.length === 0 &&
    options.trigger === RUN_TRIGGER.mergeGroup
  )
    requireFindings(findings);
  // Tests that failed without a marker, filed by their own names. A merge
  // group files only what its markers prove main fails with.
  const readable = logs
    .filter((log) => existsSync(log))
    .map((log) => readFileSync(log, "utf8"));
  const paths = {
    repoRoot: path.join(import.meta.dir, ".."),
    rootDir: options.playwrightRootDir,
  };
  const plain =
    failed && options.trigger !== RUN_TRIGGER.mergeGroup
      ? [
          ...plainFailureFindings(
            readable.flatMap((log) => plainFailures(log)),
            options.runUrl,
          ),
          ...playwrightFailureFindings(
            readable.flatMap((log) => unmarkedPlaywrightFailures(log, paths)),
            paths,
          ),
        ]
      : [];
  // Only a failed run with no failed test in it checked nothing.
  const broken = failed && findings.length === 0 && plain.length === 0;
  const context: Context = {
    runUrl: options.runUrl,
    sha: options.sha,
    source: options.source,
    date: new Date().toISOString(),
    lane: options.lane,
    trigger: options.trigger,
  };
  let judged: readonly JudgedFinding[] = [];
  const filed = await fileClasses({
    findings: broken
      ? brokenRunFindings(options.lane, options.runUrl)
      : [...findings, ...plain],
    context,
    store: options.dryRun
      ? {
          list: () => Promise.resolve([]),
          create: (title, body) => {
            console.log(`=== ${title}\n${body}\n`);
            return Promise.resolve({
              number: 1,
              title,
              body,
              createdAt: context.date,
              state: "open",
              closedAt: null,
            });
          },
          edit: () => Promise.resolve(),
          reopen: () => Promise.resolve(),
          label: () => Promise.resolve(),
        }
      : githubClassIssueStore(),
    known: new Map(),
    // Only a run that finished says anything about what it did not see.
    countsClean: options.result === RUN_RESULT.success,
    awaiting: (families) => writeSummary(awaitingSummary(families)),
    judged: (standings) => {
      judged = standings;
    },
  });
  for (const { fingerprint, issue } of filed) {
    console.log(`${fingerprint}: ${issue}`);
  }
  // Filed, and still red: the lane did not do its job.
  if (broken) requireFindings(findings);
  // A merge group decides by its own rules (fuzz-ejection.ts).
  if (!failed || options.dryRun || options.trigger === RUN_TRIGGER.mergeGroup)
    return;
  writeSummary(findingsSummary(judged));
  const unexplained = unexplainedFailures(readable);
  if (unexplained.length > 0)
    throw new UnknownFindingsError({
      message: `The run failed beyond its findings: ${unexplained.join("; ")}`,
    });
  if (options.untrackedOutput === null) {
    requireKnown(judged);
    return;
  }
  // The workflow fails in a step of its own, so that a run red over findings
  // filed here reads apart from one whose filing failed (scheduled-jobs.ts).
  const known = Result.try(() => requireKnown(judged));
  if (known.isOk()) return;
  console.error(known.error);
  appendFileSync(options.untrackedOutput, "untracked=true\n");
};

if (import.meta.main) {
  await main();
}
