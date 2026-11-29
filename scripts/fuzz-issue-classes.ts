import { panic, Result, TaggedError } from "better-result";

import {
  isRootCauseSignature,
  rootCauseOf,
  type RootCauseSignature,
  withSignature,
} from "../test/consumer-scenarios/support/root-cause";
import {
  classOfTitle,
  type FailureClass,
  failureClass,
  upgradeClassKey,
} from "./fuzz-failure-class";
import type { Context, Filed, Finding } from "./fuzz-failure-issues";

/**
 * Why a closed issue was closed, from GitHub's close reason. A `fixed` class
 * reopens when it recurs. A `superseded` (not planned) or `duplicate` one never
 * does: the failures it decided about stay closed, and any other failure of the
 * class gets an issue of its own.
 */
export type ClosedIssueDisposition =
  { type: "fixed" } | { type: "superseded" } | { type: "duplicate" };

type IssueFields = {
  number: number;
  title: string;
  body: string | null;
  /** The issue a "Duplicate of #N" comment names, for one closed without a fix. */
  duplicateOf?: number | null;
};
export type OpenIssue = IssueFields & { state: "open"; closedAt: null };
export type ClosedIssue = IssueFields & {
  state: "closed";
  closedAt: string | null;
  disposition: ClosedIssueDisposition;
};
export type Issue = OpenIssue | ClosedIssue;

export type IssueStore = {
  list: () => Promise<Issue[]>;
  create: (title: string, body: string) => Promise<Issue>;
  edit: (number: number, body: string) => Promise<void>;
  /** Reopen with a comment saying why; a reopen is never silent. */
  reopen: (number: number, comment: string) => Promise<void>;
  /** Add (`present`) or remove a label; the reporter never closes an issue. */
  label?: (number: number, name: string, present: boolean) => Promise<void>;
};

/** A run found more new classes than the reporter may open issues for. */
export class NewIssueCapError extends TaggedError("NewIssueCapError")<{
  message: string;
}> {}

export type SeedRow = {
  fingerprint: string;
  fixture?: string;
  flow: string;
  mode: string;
  seed: number;
  path: string | null;
  repro: string;
  replays: string[];
  evidence: string;
  firstSeenRun: string;
};
type LaneState = { lane: string; lastRun: string; cleanRuns: number };
type SignatureState = { fingerprint: string; lanes: LaneState[] };
export type ClassState = {
  key: string;
  runs: string[];
  seeds: SeedRow[];
  signatures: SignatureState[];
  /** The root-cause signatures this issue tracks (support/root-cause.ts). */
  causes: string[];
  /** Fingerprint → root-cause signature: how old identities find their bucket. */
  aliases: Record<string, string>;
  /** The first root cause filed here, for the issue's text. */
  cause?: RootCauseSignature;
  /** The symptom class a root-cause bucket was opened under. */
  symptom?: string;
  /** How often the class came back after it was closed or went quiet. */
  recurrences: number;
  /** Every lane that saw it has run clean long enough; the label says so too. */
  quiet: boolean;
};
const STATE_MARKER = "fuzz-class-state";
export const MAX_NEW_ISSUES = 5;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isSeedRow = (value: unknown): value is SeedRow =>
  isRecord(value) &&
  typeof value["fingerprint"] === "string" &&
  /^[0-9a-f]{16}$/u.test(value["fingerprint"]) &&
  (value["fixture"] === undefined || typeof value["fixture"] === "string") &&
  typeof value["flow"] === "string" &&
  typeof value["mode"] === "string" &&
  typeof value["seed"] === "number" &&
  Number.isSafeInteger(value["seed"]) &&
  (value["path"] === null || typeof value["path"] === "string") &&
  typeof value["repro"] === "string" &&
  !value["repro"].includes("\n") &&
  Array.isArray(value["replays"]) &&
  value["replays"].every(
    (replay: unknown) => typeof replay === "string" && !replay.includes("\n"),
  ) &&
  typeof value["evidence"] === "string" &&
  typeof value["firstSeenRun"] === "string";

/** A stored key in today's form, or undefined when it is not a key. */
const currentKey = (json: string): string | undefined => {
  const parsed = Result.try((): unknown => JSON.parse(json));
  if (parsed.isErr()) return undefined;
  const parts: unknown = parsed.value;
  if (
    !Array.isArray(parts) ||
    !parts.every((part: unknown) => typeof part === "string")
  ) {
    return undefined;
  }
  return upgradeClassKey(parts);
};

const readClassState = (
  body: string | null,
  key: string,
): ClassState | null => {
  const json = body?.match(/<!-- fuzz-class-state (\{[^\n]*\}) -->/u)?.at(1);
  if (json === undefined) return null;
  const parsed = Result.try((): unknown => JSON.parse(json));
  if (parsed.isErr()) return null;
  const value = parsed.value;
  if (
    !isRecord(value) ||
    typeof value["key"] !== "string" ||
    currentKey(value["key"]) !== key ||
    !Array.isArray(value["runs"]) ||
    !value["runs"].every((run: unknown) => typeof run === "string") ||
    !Array.isArray(value["seeds"]) ||
    !value["seeds"].every(isSeedRow) ||
    (value["signatures"] !== undefined &&
      (!Array.isArray(value["signatures"]) ||
        !value["signatures"].every(
          (signature: unknown) =>
            isRecord(signature) &&
            typeof signature["fingerprint"] === "string" &&
            Array.isArray(signature["lanes"]) &&
            signature["lanes"].every(
              (lane: unknown) =>
                isRecord(lane) &&
                typeof lane["lane"] === "string" &&
                typeof lane["lastRun"] === "string" &&
                typeof lane["cleanRuns"] === "number",
            ),
        )))
  )
    return null;
  const seeds: SeedRow[] = value["seeds"];
  const tracked = value["signatures"] as SignatureState[] | undefined;
  const causes = value["causes"];
  const aliases = value["aliases"];
  const recurrences = value["recurrences"];
  const signature = /^[0-9a-f]{16}$/u;
  return {
    key,
    runs: [...new Set(value["runs"])],
    seeds,
    causes: Array.isArray(causes)
      ? causes.filter(
          (cause: unknown): cause is string =>
            typeof cause === "string" && signature.test(cause),
        )
      : [],
    aliases: isRecord(aliases)
      ? Object.fromEntries(
          Object.entries(aliases).filter(
            (entry): entry is [string, string] =>
              signature.test(entry[0]) &&
              typeof entry[1] === "string" &&
              signature.test(entry[1]),
          ),
        )
      : {},
    ...(typeof value["symptom"] === "string"
      ? { symptom: value["symptom"] }
      : {}),
    ...(isRootCauseSignature(value["cause"]) ? { cause: value["cause"] } : {}),
    recurrences:
      typeof recurrences === "number" && Number.isSafeInteger(recurrences)
        ? Math.max(0, recurrences)
        : 0,
    quiet: value["quiet"] === true,
    // A class filed before signatures were tracked has only its seed rows.
    // Every one of their fingerprints becomes a signature without lanes, so
    // the class closes only once each has a lane that reproduced it.
    signatures:
      tracked === undefined || tracked.length === 0
        ? [...new Set(seeds.map(({ fingerprint }) => fingerprint))].map(
            (fingerprint) => ({
              fingerprint,
              lanes: [],
            }),
          )
        : tracked,
  };
};

const markedKey = (issue: Issue): string | undefined => {
  const marker = issue.body?.match(/<!-- fuzz-class: (.*?) -->/u)?.at(1);
  return marker === undefined ? undefined : currentKey(marker);
};

const legacyState = (issue: Issue): Record<string, unknown> | null => {
  const marker = issue.body
    ?.match(/<!-- fuzz-failure-state (\{[^\n]*\}) -->/u)
    ?.at(1);
  if (marker === undefined) return null;
  const parsed = Result.try((): unknown => JSON.parse(marker));
  return parsed.isOk() && isRecord(parsed.value) ? parsed.value : null;
};

const legacyIdentity = (issue: Issue): string[] => {
  const state = legacyState(issue);
  if (state === null) return [];
  return [state["fingerprint"], state["primary"]].filter(
    (value): value is string =>
      typeof value === "string" && /^[0-9a-f]{16}$/u.test(value),
  );
};
const legacyKey = (issue: Issue): string | undefined =>
  classOfTitle(issue.title)?.key;

const lowestNumbered = (issues: readonly Issue[]): Issue | undefined =>
  issues.toSorted((a, b) => a.number - b.number).at(0);

const latestClosed = (issues: readonly Issue[]): Issue | undefined =>
  issues
    .toSorted(
      (a, b) =>
        (Date.parse(b.closedAt ?? "") || 0) -
          (Date.parse(a.closedAt ?? "") || 0) || b.number - a.number,
    )
    .at(0);

/**
 * Closed without a fix (superseded or duplicate): the closures a duplicate
 * comment redirects, and that a recurrence never reopens.
 */
export const closedWithoutFix = (issue: Issue): boolean => {
  if (issue.state === "open") return false;
  const { disposition } = issue;
  switch (disposition.type) {
    case "fixed":
      return false;
    case "superseded":
    case "duplicate":
      return true;
    default: {
      const unhandled: never = disposition;
      return panic(
        `Unhandled closed issue disposition ${JSON.stringify(unhandled)}`,
      );
    }
  }
};

/** The issue the last "Duplicate of #N" comment names. */
export const duplicateTarget = (comments: readonly string[]): number | null => {
  const target = comments
    .flatMap((comment) => [
      ...comment.matchAll(/^\s*Duplicate of #(\d+)\b/gimu),
    ])
    .at(-1)
    ?.at(1);
  return target === undefined ? null : Number(target);
};

/**
 * Follow duplicate closures to the issue that stands for them: an issue of
 * the list, or only its number when the list does not have it.
 */
const duplicateEnd = (
  issue: Issue,
  byNumber: ReadonlyMap<number, Issue>,
): Issue | number => {
  const seen = new Set<number>();
  let current = issue;
  while (closedWithoutFix(current) && typeof current.duplicateOf === "number") {
    seen.add(current.number);
    if (seen.has(current.duplicateOf)) break;
    const next = byNumber.get(current.duplicateOf);
    if (next === undefined) return current.duplicateOf;
    current = next;
  }
  return current;
};

type ClassGroup = {
  signature: FailureClass;
  rows: SeedRow[];
  /** The findings of the class. */
  fingerprints: Set<string>;
  /** Every fingerprint an issue that predates class markers may know a row by. */
  identities: Set<string>;
  /** Every distinct root cause of the group, by signature. */
  causes: Map<string, RootCauseSignature>;
  /** Each fingerprint's root-cause signature (the last one seen, for lookup). */
  aliases: Map<string, string>;
  /** A closed issue of the class this failure had before root causes, to link. */
  previous?: number;
  /** The symptom class of a new root-cause bucket, to find its predecessors by. */
  symptom?: string;
};

/** The issue a class reports to, or the number of one it may only point at. */
const classIssue = (
  group: ClassGroup,
  issues: readonly Issue[],
): Issue | number | undefined => {
  const { key } = group.signature;
  // In order: the class marker; then, on issues without one, an exact
  // fingerprint, then the failure message of the title.
  const matching = issues.filter((issue) => {
    const marked = markedKey(issue);
    if (marked !== undefined) return marked === key;
    return (
      legacyIdentity(issue).some((identity) =>
        group.identities.has(identity),
      ) || legacyKey(issue) === key
    );
  });
  const open = lowestNumbered(matching.filter(({ state }) => state === "open"));
  if (open !== undefined) return open;
  const byNumber = new Map(issues.map((issue) => [issue.number, issue]));
  const ends = matching.map((issue) => duplicateEnd(issue, byNumber));
  // A duplicate's target that reports another class is pointed at, never rewritten.
  const foreign = (end: Issue | number): boolean => {
    if (typeof end === "number") return true;
    const marked = markedKey(end);
    return marked !== undefined && marked !== key;
  };
  const own = [...new Set(ends.filter((end): end is Issue => !foreign(end)))];
  const openEnd = lowestNumbered(own.filter(({ state }) => state === "open"));
  if (openEnd !== undefined) return openEnd;
  const elsewhere = ends
    .filter(foreign)
    .map((end) => (typeof end === "number" ? end : end.number))
    .toSorted((a, b) => a - b)
    .at(0);
  return elsewhere ?? latestClosed(own);
};

const rowIdentity = ({ fingerprint, seed, path }: SeedRow): string =>
  JSON.stringify([fingerprint, seed, path]);
const tableCell = (value: string): string =>
  value.replaceAll("|", "\\|").replaceAll("\n", " ").replaceAll("`", "\\`");

type ClassBodyOptions = {
  signature: FailureClass;
  state: ClassState;
  note: string | null;
  legacyReport: string | null;
};
const preservedBodyFields = (
  body: string | null,
): Pick<ClassBodyOptions, "note" | "legacyReport"> => ({
  note:
    body
      ?.split("\n")
      .find(
        (line) =>
          line.startsWith("Regressed:") ||
          line.startsWith("Previous occurrence:"),
      ) ?? null,
  legacyReport:
    body
      ?.match(
        /<details><summary>Legacy report<\/summary>\n\n([\s\S]*)\n\n<\/details>\s*$/u,
      )
      ?.at(1) ?? null,
});
const renderClassBody = ({
  signature,
  state,
  note,
  legacyReport,
}: ClassBodyOptions): string => {
  const rows = state.seeds.map(
    (row) =>
      `| ${row.fingerprint} | ${tableCell(row.fixture ?? "")} | ${tableCell(row.flow)} | ${tableCell(row.mode)} | ${row.seed} | ${tableCell(row.path ?? "")} | ${tableCell(row.repro)} | ${tableCell(row.firstSeenRun)} |`,
  );
  const json = JSON.stringify(state)
    .replaceAll("<", "\\u003c")
    .replaceAll(">", "\\u003e");
  const { cause } = state;
  return [
    `Class signature: \`${signature.key}\``,
    `Failure: ${signature.message}`,
    `Seen in ${state.runs.length} distinct runs; ${state.seeds.length} replay rows.`,
    ...(note === null ? [] : [note]),
    ...(cause === undefined
      ? []
      : [
          `Root cause: \`${cause.signature}\` — invariant \`${tableCell(cause.invariant)}\` in \`${tableCell(cause.subsystem)}\``,
          ...(cause.ops === ""
            ? []
            : [`Operations: \`${tableCell(cause.ops)}\``]),
          ...(cause.delta === ""
            ? []
            : [`Delta: \`${tableCell(cause.delta)}\``]),
        ]),
    ...(state.causes.length > 1
      ? [
          `Root causes tracked here: ${state.causes.map((c) => `\`${c}\``).join(", ")}`,
        ]
      : []),
    `Recurrences: ${state.recurrences}`,
    ...(state.quiet
      ? [
          `Quiet: every lane that saw it ran clean ${QUIET_AFTER_CLEAN_RUNS} scheduled times.`,
        ]
      : []),
    "Closes only through a merged fix that pins the minimized counterexample by value with its digest and passes fresh seeds of its property.",
    "",
    "| Fingerprint | Fixture | Flow | Mode | Seed | Path | One-line repro | First seen run |",
    "| --- | --- | --- | --- | --- | --- | --- | --- |",
    ...rows,
    "",
    ...state.seeds.flatMap((row) => [
      ...row.replays
        .slice(1)
        .map(
          (replay) =>
            `Additional replay for ${row.fingerprint}, seed ${row.seed}: ${tableCell(replay)}`,
        ),
      `<details><summary>Evidence for ${row.fingerprint}, seed ${row.seed}</summary>`,
      "",
      row.evidence
        .split("\n")
        .map((line) => `    ${line}`)
        .join("\n"),
      "",
      "</details>",
    ]),
    "",
    `<!-- fuzz-class: ${signature.key.replaceAll("<", "\\u003c").replaceAll(">", "\\u003e")} -->`,
    `<!-- ${STATE_MARKER} ${json} -->`,
    ...(legacyReport === null
      ? []
      : [
          "",
          "<details><summary>Legacy report</summary>",
          "",
          legacyReport,
          "",
          "</details>",
        ]),
  ].join("\n");
};

/** GitHub refuses an issue body longer than this. */
export const CLASS_BODY_LIMIT = 65_535;
const ELLIPSIS = "…";
const clip = (text: string, length: number): string =>
  text.length > length ? `${text.slice(0, length)}${ELLIPSIS}` : text;
/** Keep a row's first (shrunk) replay and its newest ones, with its evidence clipped. */
const compactRow = (
  row: SeedRow,
  evidence: number,
  replays: number,
): SeedRow => ({
  ...row,
  replays:
    row.replays.length <= replays
      ? row.replays
      : [...row.replays.slice(0, 1), ...row.replays.slice(1 - replays)],
  evidence: clip(row.evidence, evidence),
});
const COMPACTION_STEPS = [
  { evidence: 2_000, replays: 3 },
  { evidence: 600, replays: 2 },
  { evidence: 200, replays: 1 },
] as const;

/** The oldest row a newer row of its fingerprint covers, else the oldest row. */
const droppableRow = (seeds: readonly SeedRow[]): number =>
  Math.max(
    seeds.findIndex(({ fingerprint }, index) =>
      seeds.slice(index + 1).some((later) => later.fingerprint === fingerprint),
    ),
    0,
  );

/**
 * A class body GitHub accepts. A long-lived class gathers rows until its body
 * passes the limit and every later update fails, so rows are compacted first
 * and then the oldest are dropped: first those whose fingerprint a newer row
 * still lists, then the oldest of the rest. The signature list keeps every
 * fingerprint's lane state either way.
 */
export const classBody = (options: ClassBodyOptions): string => {
  let body = renderClassBody(options);
  if (body.length <= CLASS_BODY_LIMIT) return body;
  let seeds = options.state.seeds;
  for (const step of COMPACTION_STEPS) {
    seeds = options.state.seeds.map((row) =>
      compactRow(row, step.evidence, step.replays),
    );
    body = renderClassBody({ ...options, state: { ...options.state, seeds } });
    if (body.length <= CLASS_BODY_LIMIT) return body;
  }
  while (seeds.length > 1 && body.length > CLASS_BODY_LIMIT) {
    seeds = seeds.toSpliced(droppableRow(seeds), 1);
    body = renderClassBody({ ...options, state: { ...options.state, seeds } });
  }
  if (body.length <= CLASS_BODY_LIMIT || options.legacyReport === null)
    return body;
  return renderClassBody({
    ...options,
    state: { ...options.state, seeds },
    legacyReport: clip(
      options.legacyReport,
      Math.max(
        0,
        options.legacyReport.length - (body.length - CLASS_BODY_LIMIT) - 1,
      ),
    ),
  });
};

/** What a recurring class does with the issue it reports to. */
type Recurrence =
  /** Open a new issue, linked to an earlier fixed one when there is one. */
  | { type: "create"; previous: ClosedIssue | null }
  /** Add rows to the open issue. */
  | { type: "update"; issue: OpenIssue }
  /** A class fixed recently came back: reopen it, with a comment. */
  | { type: "reopen"; issue: ClosedIssue }
  /** Closed without a fix, about exactly these failures: nothing to do. */
  | { type: "covered"; issue: ClosedIssue };

/**
 * Written while any new failure of a class was appended to its closed issue, so
 * the rows of a body carrying it are not what the closure decided about.
 */
const LEGACY_RECORDED_NOTE =
  "Closed without a fix; recurrences are recorded here and do not reopen it.";

type ClosureCoversOptions = {
  issue: ClosedIssue;
  key: string;
  rows: readonly SeedRow[];
};
/**
 * A class key can be as broad as a matcher's first line, so sharing one says
 * nothing about sharing a cause. A closure covers the exact fingerprints it
 * listed, never the rest of the class and never a shared `primary`.
 */
const closureCovers = ({ issue, key, rows }: ClosureCoversOptions): boolean => {
  if (issue.body?.includes(LEGACY_RECORDED_NOTE) === true) return false;
  const covered = new Set<unknown>([
    legacyState(issue)?.["fingerprint"],
    ...(readClassState(issue.body, key)?.seeds ?? []).map(
      ({ fingerprint }) => fingerprint,
    ),
  ]);
  return rows.every(({ fingerprint }) => covered.has(fingerprint));
};

type RecurrenceOfOptions = {
  issue: Issue | undefined;
  key: string;
  rows: readonly SeedRow[];
  causes: readonly string[];
};
/**
 * A fixed issue reopens only for a root cause it tracked; any other failure of
 * its class opens a new bucket linked to it.
 */
const recurrenceOf = ({
  issue,
  key,
  rows,
  causes,
}: RecurrenceOfOptions): Recurrence => {
  if (issue === undefined) return { type: "create", previous: null };
  if (issue.state === "open") return { type: "update", issue };
  const { disposition } = issue;
  switch (disposition.type) {
    case "superseded":
    case "duplicate":
      return closureCovers({ issue, key, rows })
        ? { type: "covered", issue }
        : { type: "create", previous: issue };
    case "fixed": {
      const tracked = readClassState(issue.body, key)?.causes ?? [];
      return causes.some((cause) => tracked.includes(cause))
        ? { type: "reopen", issue }
        : { type: "create", previous: issue };
    }
    default: {
      const unhandled: never = disposition;
      return panic(
        `Unhandled closed issue disposition ${JSON.stringify(unhandled)}`,
      );
    }
  }
};

/** Why an issue reopens: the run that saw its class again, and which fingerprints. */
type ReopenCommentOptions = {
  run: string;
  fingerprints: readonly [string, ...string[]];
};
export const reopenComment = ({
  run,
  fingerprints,
}: ReopenCommentOptions): string =>
  [
    `Reopening: this class recurred in ${run}.`,
    "",
    `Recurring fingerprints: ${fingerprints.map((fingerprint) => `\`${fingerprint}\``).join(", ")}`,
  ].join("\n");

type FileClassesOptions = {
  findings: readonly Finding[];
  context: Context;
  store: IssueStore;
  known: ReadonlyMap<string, string>;
  maxNewIssues?: number;
  /**
   * Whether this run may count as clean for the classes it did not see. A run
   * that failed without producing findings broke before it checked anything,
   * so it never does, whatever triggered it.
   */
  countsClean?: boolean;
  /**
   * Whether a root cause no issue tracks may join an open issue of its old
   * symptom class. The nightly reporter does, so old issues keep their
   * history; filing triage buckets does not: each bucket is its own issue.
   */
  adoptLegacy?: boolean;
};

/** The root cause a record files under; markers written before causes get one from their text. */
export const causeOfRecord = (record: Finding["record"]): RootCauseSignature =>
  record.marker.cause ??
  withSignature(
    rootCauseOf({
      test: record.marker.test,
      failure: new Error(
        [record.marker.assertion, record.marker.diff ?? ""].join("\n"),
      ),
      ...(record.marker.flow === undefined ? {} : { flow: record.marker.flow }),
    }),
  );

const rootCauseKey = (signature: string): string =>
  JSON.stringify(["root-cause", signature]);

const ROOT_TITLE_LIMIT = 200;

/**
 * The class a root cause opens when no issue tracks it yet: titled like the
 * symptom class it had before, with the root-cause signature's first eight
 * digits, since one symptom can now have several buckets.
 */
const rootCauseClass = (
  cause: RootCauseSignature,
  legacy: FailureClass,
): FailureClass => {
  const suffix = ` [${cause.signature.slice(0, 8)}]`;
  const title =
    legacy.title.length + suffix.length > ROOT_TITLE_LIMIT
      ? `${legacy.title.slice(0, ROOT_TITLE_LIMIT - suffix.length - 1)}…`
      : legacy.title;
  return {
    ...legacy,
    key: rootCauseKey(cause.signature),
    title: `${title}${suffix}`,
  };
};

/** Every issue's class state, read without knowing its key. */
export const stateOfIssue = (issue: Issue): ClassState | null => {
  const key = markedKey(issue);
  return key === undefined ? null : readClassState(issue.body, key);
};

/** The issue that tracks `signature`, open first, else the latest closed one. */
const issueOfCause = (
  signature: string,
  fingerprints: readonly string[],
  issues: readonly Issue[],
): Issue | undefined => {
  const matching = issues.filter((issue) => {
    const state = stateOfIssue(issue);
    if (state === null) return false;
    return (
      state.causes.includes(signature) ||
      fingerprints.some(
        (fingerprint) => state.aliases[fingerprint] === signature,
      )
    );
  });
  return (
    lowestNumbered(matching.filter(({ state }) => state === "open")) ??
    latestClosed(matching)
  );
};

/** Every root cause an issue tracks (or aliases), with the issue that tracks it. */
export const causesTrackedBy = (
  issues: readonly Issue[],
): Map<string, number> => {
  const tracked = new Map<string, number>();
  for (const issue of issues) {
    const state = stateOfIssue(issue);
    if (state === null) continue;
    for (const cause of [...state.causes, ...Object.values(state.aliases)])
      if (!tracked.has(cause)) tracked.set(cause, issue.number);
  }
  return tracked;
};

export const QUIET_LABEL = {
  name: "fuzz-quiet",
  color: "c5def5",
  description:
    "No sighting in the clean scheduled runs it needs; stays open until a fix pins its counterexample",
};
export const QUIET_AFTER_CLEAN_RUNS = 7;

export const fileClasses = async ({
  findings,
  context,
  store,
  known,
  maxNewIssues = MAX_NEW_ISSUES,
  countsClean = true,
  adoptLegacy = true,
}: FileClassesOptions): Promise<Filed[]> => {
  const run =
    context.runUrl ?? `${context.source}:${context.sha ?? context.date}`;
  const filed = new Map<string, Set<string>>();
  const groups = new Map<string, ClassGroup>();
  const issues = await store.list();
  type Pending = {
    fingerprint: string;
    record: Finding["record"];
    legacy: FailureClass;
    cause: RootCauseSignature;
    identities: string[];
  };
  const records: Pending[] = [];
  // Every identity this run knows a symptom class by: one record known to a
  // legacy issue takes its class's other records there too.
  const legacyIdentities = new Map<string, Set<string>>();
  for (const finding of findings) {
    const fingerprint = finding.record.marker.fingerprint;
    const tracked =
      known.get(fingerprint) ??
      known.get(finding.record.marker.primary ?? fingerprint);
    if (tracked !== undefined) {
      filed.set(fingerprint, new Set([tracked]));
      continue;
    }
    for (const record of finding.records) {
      const legacy = failureClass(record.marker.test, record.marker.assertion);
      const identities = [
        record.marker.fingerprint,
        ...(record.marker.primary === undefined ? [] : [record.marker.primary]),
      ];
      const seen = legacyIdentities.get(legacy.key) ?? new Set<string>();
      for (const identity of identities) seen.add(identity);
      legacyIdentities.set(legacy.key, seen);
      records.push({
        fingerprint,
        record,
        legacy,
        cause: causeOfRecord(record),
        identities,
      });
    }
  }
  // One destination per root cause for the whole run: an issue that tracks
  // it (or an alias of it); else an open issue of a symptom class any of its
  // records had before root causes, which takes the cause as an alias; else
  // a new bucket of its own, linked to the latest fixed issue of its class.
  type Destination = {
    signature: FailureClass;
    previous: number | null;
    symptom?: string;
  };
  const destinations = new Map<string, Destination>();
  const byCause = new Map<string, Pending[]>();
  for (const pending of records) {
    const members = byCause.get(pending.cause.signature) ?? [];
    members.push(pending);
    byCause.set(pending.cause.signature, members);
  }
  const legacyGroup = (
    legacy: FailureClass,
    identities: Set<string>,
  ): ClassGroup => ({
    signature: legacy,
    rows: [],
    fingerprints: identities,
    identities,
    causes: new Map(),
    aliases: new Map(),
  });
  for (const [cause, members] of byCause) {
    const [first] = members;
    if (first === undefined) continue;
    const owner = issueOfCause(
      cause,
      members.flatMap(({ identities }) => identities),
      issues,
    );
    if (owner !== undefined) {
      destinations.set(cause, {
        signature: {
          ...first.legacy,
          key: markedKey(owner) ?? first.legacy.key,
        },
        previous: null,
      });
      continue;
    }
    if (!adoptLegacy) {
      destinations.set(cause, {
        signature: rootCauseClass(first.cause, first.legacy),
        previous: null,
        symptom: first.legacy.key,
      });
      continue;
    }
    let chosen: FailureClass | undefined;
    let previous: number | null = null;
    for (const { legacy, identities } of members) {
      const legacyIssue = classIssue(
        legacyGroup(
          legacy,
          legacyIdentities.get(legacy.key) ?? new Set(identities),
        ),
        issues,
      );
      if (typeof legacyIssue === "number" || legacyIssue?.state === "open") {
        chosen = legacy;
        break;
      }
      if (legacyIssue !== undefined && previous === null)
        previous = legacyIssue.number;
    }
    if (chosen !== undefined) {
      destinations.set(cause, { signature: chosen, previous: null });
      continue;
    }
    const symptoms = new Set(members.map(({ legacy }) => legacy.key));
    // A fixed bucket of the same symptom class is linked, never reopened.
    const predecessor = latestClosed(
      issues.filter((issue) => {
        const state = stateOfIssue(issue);
        return (
          issue.state === "closed" &&
          state?.symptom !== undefined &&
          symptoms.has(state.symptom)
        );
      }),
    );
    destinations.set(cause, {
      signature: rootCauseClass(first.cause, first.legacy),
      previous: previous ?? predecessor?.number ?? null,
      symptom: first.legacy.key,
    });
  }
  for (const { fingerprint, record, legacy, cause } of records) {
    const destination = destinations.get(cause.signature);
    if (destination === undefined)
      return panic(`Root cause ${cause.signature} has no destination`);
    const { signature, previous, symptom } = destination;
    let group = groups.get(signature.key);
    if (group === undefined) {
      group = {
        signature,
        rows: [],
        fingerprints: new Set(),
        identities: new Set(),
        causes: new Map(),
        aliases: new Map(),
        ...(previous === null ? {} : { previous }),
        ...(symptom === undefined ? {} : { symptom }),
      };
      groups.set(signature.key, group);
    }
    group.fingerprints.add(fingerprint);
    group.identities.add(record.marker.fingerprint);
    if (record.marker.primary !== undefined)
      group.identities.add(record.marker.primary);
    group.causes.set(cause.signature, cause);
    group.aliases.set(record.marker.fingerprint, cause.signature);
    const replays =
      record.replays.length > 0 ? record.replays : [record.marker.repro];
    group.rows.push({
      fingerprint: record.marker.fingerprint,
      fixture: legacy.fixture,
      flow: record.marker.flow ?? legacy.flow,
      mode: legacy.mode,
      seed: record.marker.seed,
      path: record.marker.path,
      repro: replays.at(0) ?? record.marker.repro,
      replays: [...replays],
      evidence: [
        record.error,
        record.marker.diff ?? "",
        record.flow === undefined
          ? ""
          : JSON.stringify(record.flow).slice(0, 600),
      ].join("\n"),
      firstSeenRun: run,
    });
  }
  const file = (fingerprints: ReadonlySet<string>, issue: number): void => {
    for (const fingerprint of fingerprints) {
      const references = filed.get(fingerprint) ?? new Set<string>();
      references.add(`#${issue}`);
      filed.set(fingerprint, references);
    }
  };
  const pending: { title: string; body: string; fingerprints: Set<string> }[] =
    [];
  for (const group of groups.values()) {
    const { signature, rows, fingerprints } = group;
    const previous = adoptLegacy
      ? classIssue(group, issues)
      : lowestNumbered(
          issues.filter((issue) => markedKey(issue) === signature.key),
        );
    if (typeof previous === "number") {
      file(fingerprints, previous);
      continue;
    }
    const recurrence = recurrenceOf({
      issue: previous,
      key: signature.key,
      rows,
      causes: [...group.causes.keys()],
    });
    if (recurrence.type === "covered") {
      file(fingerprints, recurrence.issue.number);
      continue;
    }
    const reused = recurrence.type === "create" ? null : recurrence.issue;
    const previousState =
      reused === null ? null : readClassState(reused.body, signature.key);
    let legacyReport: string | null = null;
    if (reused !== null) {
      if (previousState === null) legacyReport = reused.body;
      else legacyReport = preservedBodyFields(reused.body).legacyReport;
    }
    const state: ClassState = previousState ?? {
      key: signature.key,
      runs: [],
      seeds: [],
      signatures: [],
      causes: [],
      aliases: {},
      recurrences: 0,
      quiet: false,
    };
    let changed = false;
    if (!state.runs.includes(run)) {
      state.runs.push(run);
      changed = true;
    }
    for (const [signatureOfCause, cause] of group.causes) {
      if (!state.causes.includes(signatureOfCause)) {
        state.causes.push(signatureOfCause);
        changed = true;
      }
      if (state.cause === undefined) {
        state.cause = cause;
        changed = true;
      }
    }
    for (const [fingerprint, signatureOfCause] of group.aliases) {
      if (state.aliases[fingerprint] !== signatureOfCause) {
        state.aliases[fingerprint] = signatureOfCause;
        changed = true;
      }
    }
    if (group.symptom !== undefined && state.symptom === undefined) {
      state.symptom = group.symptom;
      changed = true;
    }
    // Seen again after it went quiet, or reopened: it recurred.
    const recurred = recurrence.type === "reopen" || state.quiet;
    if (recurred) {
      state.recurrences += 1;
      changed = true;
    }
    const wasQuiet = state.quiet;
    state.quiet = false;
    const identities = new Map(
      state.seeds.map((row) => [rowIdentity(row), row]),
    );
    for (const row of rows) {
      const identity = rowIdentity(row);
      const existing = identities.get(identity);
      if (existing !== undefined) {
        for (const replay of row.replays) {
          if (existing.replays.includes(replay)) continue;
          existing.replays.push(replay);
          changed = true;
        }
        continue;
      }
      identities.set(identity, row);
      state.seeds.push(row);
      changed = true;
    }
    for (const fingerprint of fingerprints) {
      let tracked = state.signatures.find(
        (item) => item.fingerprint === fingerprint,
      );
      if (tracked === undefined) {
        tracked = { fingerprint, lanes: [] };
        state.signatures.push(tracked);
        changed = true;
      }
      if (context.trigger === "scheduled") {
        const lane = tracked.lanes.find((item) => item.lane === context.lane);
        if (lane === undefined)
          tracked.lanes.push({
            lane: context.lane,
            lastRun: run,
            cleanRuns: 0,
          });
        else if (lane.lastRun !== run || lane.cleanRuns !== 0) {
          lane.lastRun = run;
          lane.cleanRuns = 0;
        }
      }
    }
    const oldNote = preservedBodyFields(reused?.body ?? null).note;
    let note: string | null;
    switch (recurrence.type) {
      case "create": {
        const linked = recurrence.previous?.number ?? group.previous;
        note = linked === undefined ? null : `Previous occurrence: #${linked}.`;
        break;
      }
      case "update":
        note = recurred ? `Regressed: this class recurred in ${run}.` : oldNote;
        break;
      case "reopen":
        note = `Regressed: this class recurred in ${run}.`;
        break;
      default: {
        const unhandled: never = recurrence;
        return panic(`Unhandled class recurrence ${JSON.stringify(unhandled)}`);
      }
    }
    const body = classBody({ signature, state, note, legacyReport });
    if (recurrence.type === "create") {
      const { title } = signature;
      pending.push({
        title: title.length > 240 ? `${title.slice(0, 239)}…` : title,
        body,
        fingerprints,
      });
      continue;
    }
    const { issue } = recurrence;
    if (recurrence.type === "reopen") {
      const [first, ...rest] = [
        ...new Set(rows.map((row) => row.fingerprint)),
      ].toSorted();
      if (first === undefined)
        return panic(`Failure class ${signature.key} has no rows`);
      await store.reopen(
        issue.number,
        reopenComment({ run, fingerprints: [first, ...rest] }),
      );
      const index = issues.indexOf(issue);
      if (index < 0)
        return panic(`Issue #${issue.number} is not in the listed issues`);
      issues[index] = {
        number: issue.number,
        title: issue.title,
        body,
        state: "open",
        closedAt: null,
        duplicateOf: issue.duplicateOf ?? null,
      };
      await store.edit(issue.number, body);
    } else if (changed) {
      issue.body = body;
      await store.edit(issue.number, body);
    }
    if (wasQuiet) await store.label?.(issue.number, QUIET_LABEL.name, false);
    file(fingerprints, issue.number);
  }
  // Existing issues are updated above whatever happens here. A run that would
  // open more issues than the cap opens none and fails instead.
  if (pending.length > maxNewIssues) {
    throw new NewIssueCapError({
      message: [
        `Refusing to open ${pending.length} fuzz failure issues in one run (limit ${maxNewIssues}); none were opened.`,
        ...pending.map(({ title }) => `  ${title}`),
      ].join("\n"),
    });
  }
  for (const { title, body, fingerprints } of pending) {
    const issue = await store.create(title, body);
    file(fingerprints, issue.number);
  }
  // Clean runs never close an issue: a class that stops showing up is quiet,
  // not fixed. It closes only through a fix that pins its counterexample.
  if (context.trigger === "scheduled" && countsClean) {
    const activeKeys = new Set(groups.keys());
    for (const issue of issues) {
      if (issue.state !== "open") continue;
      const key = markedKey(issue);
      if (key === undefined || activeKeys.has(key)) continue;
      const state = readClassState(issue.body, key);
      if (state === null) continue;
      // Only a lane that reproduced a signature counts its clean runs.
      let changed = false;
      for (const signature of state.signatures) {
        const lane = signature.lanes.find((item) => item.lane === context.lane);
        if (lane === undefined || lane.lastRun === run) continue;
        lane.lastRun = run;
        lane.cleanRuns += 1;
        changed = true;
      }
      if (!changed) continue;
      const quiet = state.signatures.every(
        ({ lanes }) =>
          lanes.length > 0 &&
          lanes.every(({ cleanRuns }) => cleanRuns >= QUIET_AFTER_CLEAN_RUNS),
      );
      const turnsQuiet = quiet && !state.quiet;
      state.quiet = quiet;
      const generated = failureClass(
        "Consumer flow",
        issue.title.replace(/^.*?: /u, ""),
      );
      const failure =
        /^Failure: (.*)$/mu.exec(issue.body ?? "")?.at(1) ?? generated.message;
      const preserved = preservedBodyFields(issue.body);
      await store.edit(
        issue.number,
        classBody({
          signature: { ...generated, key, message: failure },
          state,
          ...preserved,
        }),
      );
      if (turnsQuiet) await store.label?.(issue.number, QUIET_LABEL.name, true);
    }
  }
  return [...filed].flatMap(([fingerprint, references]) =>
    [...references].map((issue) => ({ fingerprint, issue })),
  );
};
