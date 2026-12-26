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
 * Why a closed issue was closed, from GitHub's close reason. A `fixed` family
 * that fails again within `REOPEN_WITHIN_MS` reopens: the fix did not hold.
 * A `superseded` (not planned) or `duplicate` closure keeps the exact
 * failures it listed closed.
 */
export type ClosedIssueDisposition =
  { type: "fixed" } | { type: "superseded" } | { type: "duplicate" };

type IssueFields = {
  number: number;
  title: string;
  body: string | null;
  /** ISO time GitHub opened it; the brake on new issues counts these. */
  createdAt: string;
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
  /** The commit a closing pull request merged, or null for a manual close. */
  closingCommit?: (number: number) => Promise<string | null>;
};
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
  /** Fingerprint → root-cause signature of each row. */
  aliases: Record<string, string>;
  /** The first root cause filed here, for the issue's text. */
  cause?: RootCauseSignature;
  /** The family a root-cause bucket was opened under; family issues are keyed by it. */
  symptom?: string;
  /** How often the family came back after it went quiet. */
  recurrences: number;
  /** Every lane that saw it has run clean long enough; the label says so too. */
  quiet: boolean;
  /**
   * Fingerprints a merged fix already closed this issue for. A reopen keeps
   * them unless they fail again; closing it again needs evidence for the rest.
   */
  fixed: string[];
};
const STATE_MARKER = "fuzz-class-state";
const DAY_MS = 24 * 60 * 60 * 1_000;
/** A fixed family that fails again this soon after its close reopens. */
export const REOPEN_WITHIN_MS = 14 * DAY_MS;
/**
 * A brake against a runaway generator: new issues every lane together may
 * open in `NEW_ISSUE_WINDOW_MS`, counted from the issues' own creation times
 * when a run files (each lane reports through the `fuzz-failure-issues`
 * concurrency group, one run at a time). A family past it is listed on the
 * standing issue of families awaiting one, never left unfiled.
 */
export const NEW_ISSUE_BRAKE = 10;
export const NEW_ISSUE_WINDOW_MS = DAY_MS;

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

/** A class state this filer wrote and someone or something broke. */
export class ClassStateError extends TaggedError("ClassStateError")<{
  message: string;
}> {}

const CLASS_STATE = /<!-- fuzz-class-state (\{[^\n]*\}|[^\n]*?) -->/u;

// Some archived terminal logs contain a single backslash before a
// caret-encoded SGR sequence. Quote that backslash as literal evidence.
// Never repair identifiers, replay commands or arbitrary JSON escapes.
const quoteLegacyColors = (json: string): string =>
  json.replaceAll(/"evidence":"(?:[^"\\]|\\.)*"/gu, (field) =>
    field.replaceAll(/(?<!\\)\\\^\[\[[0-9;]*m/gu, "\\$&"),
  );

/**
 * The class state an issue carries, or null when it carries none. State that
 * is there but unreadable fails the run: rebuilding it would drop the rows
 * and fingerprints the closure check and the filer rely on.
 */
const readClassState = (
  issue: Pick<Issue, "number" | "body">,
  key: string,
): ClassState | null => {
  const json = issue.body?.match(CLASS_STATE)?.at(1);
  if (json === undefined) return null;
  const malformed = (reason: string) =>
    new ClassStateError({
      message: `Issue #${issue.number} has a malformed ${STATE_MARKER} (${reason}); restore it from the issue's edit history or remove the marker line.`,
    });
  let parsed = Result.try((): unknown => JSON.parse(json));
  if (parsed.isErr()) {
    const quoted = quoteLegacyColors(json);
    if (quoted === json) throw malformed("not JSON");
    parsed = Result.try((): unknown => JSON.parse(quoted));
    if (parsed.isErr()) throw malformed("not JSON");
  }
  const value = parsed.value;
  if (
    isRecord(value) &&
    typeof value["key"] === "string" &&
    currentKey(value["key"]) !== key
  )
    throw malformed(`its key is not the issue's ${key}`);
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
    throw malformed("fields are missing or of the wrong type");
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
    fixed: Array.isArray(value["fixed"])
      ? value["fixed"].filter(
          (fingerprint: unknown): fingerprint is string =>
            typeof fingerprint === "string" && signature.test(fingerprint),
        )
      : [],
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

const markedKey = (issue: Pick<Issue, "body">): string | undefined => {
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

/** Closed without a fix (superseded or duplicate): it keeps the failures it listed closed. */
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

const ROOT_CAUSE_KEY = /^\["root-cause",/u;
/** The bucket suffix titles of root-cause issues carry. */
const BUCKET_SUFFIX = / \[[0-9a-f]{8}\]$/u;

/**
 * The invariant family an issue reports (a `failureClass` key): a root-cause
 * bucket's symptom class, else its class marker, else the class its title
 * names.
 */
export const familyOfIssue = (issue: Issue): string | undefined => {
  const key = markedKey(issue);
  if (key !== undefined) {
    const symptom = readClassState(issue, key)?.symptom;
    if (symptom !== undefined) return symptom;
    if (!ROOT_CAUSE_KEY.test(key)) return key;
  }
  return classOfTitle(issue.title.replace(BUCKET_SUFFIX, ""))?.key;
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
    "One issue per invariant family: new signatures and seeds of it are added here as rows. Closes only through a merged fix that pins a minimized counterexample by value with its digest and passes fresh seeds of its property; a failure within 14 days of that reopens it, and it closes again only through a fix that adds new evidence; a later failure opens a new issue linking this one.",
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

/**
 * Written while any new failure of a class was appended to its closed issue, so
 * the rows of a body carrying it are not what the closure decided about.
 */
const LEGACY_RECORDED_NOTE =
  "Closed without a fix; recurrences are recorded here and do not reopen it.";

/**
 * The fingerprints a closure without a fix decided about. A family is as
 * broad as an invariant, so sharing one says nothing about sharing a cause:
 * a closure covers the exact fingerprints it listed, never the rest of the
 * family and never a shared `primary`.
 */
const coveredFingerprints = (issue: ClosedIssue): Set<string> => {
  if (
    !closedWithoutFix(issue) ||
    issue.body?.includes(LEGACY_RECORDED_NOTE) === true
  )
    return new Set();
  const key = markedKey(issue);
  const legacy = legacyState(issue)?.["fingerprint"];
  return new Set([
    ...(typeof legacy === "string" ? [legacy] : []),
    ...(key === undefined ? [] : (readClassState(issue, key)?.seeds ?? [])).map(
      ({ fingerprint }) => fingerprint,
    ),
  ]);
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

/** Every fingerprint a class state lists, in its rows or its signatures. */
export const listedFingerprints = (
  state: Pick<ClassState, "seeds" | "signatures">,
): string[] => [
  ...new Set([
    ...state.signatures.map(({ fingerprint }) => fingerprint),
    ...state.seeds.map(({ fingerprint }) => fingerprint),
  ]),
];

/** Every issue's class state, read without knowing its key. */
export const stateOfIssue = (
  issue: Pick<Issue, "number" | "body">,
): ClassState | null => {
  const key = markedKey(issue);
  return key === undefined ? null : readClassState(issue, key);
};

/**
 * The fingerprints filing would add nothing for, with the issue that has
 * them: the rows of an open issue, and what a closure without a fix listed.
 * A fixed issue tracks nothing: its family failing again reopens or links it.
 */
export const fingerprintsTrackedBy = (
  issues: readonly Issue[],
): Map<string, number> => {
  const tracked = new Map<string, number>();
  for (const issue of issues.toSorted((a, b) => a.number - b.number)) {
    const fingerprints =
      issue.state === "open"
        ? listedFingerprints(
            stateOfIssue(issue) ?? { seeds: [], signatures: [] },
          )
        : [...coveredFingerprints(issue)];
    for (const fingerprint of fingerprints)
      if (!tracked.has(fingerprint)) tracked.set(fingerprint, issue.number);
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

/**
 * Where a finding stood when its run filed it. Only `open` is known work: a
 * closed issue says it is settled, which the finding contradicts, and one
 * past the brake has no issue of its own yet.
 */
export type FindingStanding =
  "open" | "opened" | "reopened" | "closed" | "awaiting";
export type JudgedFinding = {
  fingerprint: string;
  /** The issue it was filed to, as `#<number>`. */
  issue: string;
  standing: FindingStanding;
  /** Whether its issue listed this very fingerprint before the run. */
  isListed: boolean;
};

type FileClassesOptions = {
  findings: readonly Finding[];
  context: Context;
  store: IssueStore;
  known: ReadonlyMap<string, string>;
  /** Whether the commit a fix merged is in the run's history. */
  isAncestor?: (ancestor: string, descendant: string) => Promise<Ancestry>;
  /** Told the families the brake listed on the standing issue, for the run's summary. */
  awaiting?: (families: readonly AwaitingFamily[]) => void;
  /** Told where each finding stood, for the run's verdict. */
  judged?: (findings: readonly JudgedFinding[]) => void;
  /**
   * Whether this run may count as clean for the families it did not see. A
   * run that failed without producing findings broke before it checked
   * anything, so it never does, whatever triggered it.
   */
  countsClean?: boolean;
};

/** One failure record of a run, as the row it adds to its family's issue. */
type Entry = {
  /** The finding it belongs to, as the caller knows it. */
  fingerprint: string;
  row: SeedRow;
  cause: RootCauseSignature;
  /** Every fingerprint an issue that predates class markers may know it by. */
  identities: string[];
};
type FamilyGroup = { signature: FailureClass; entries: Entry[] };

const emptyState = (key: string): ClassState => ({
  key,
  runs: [],
  seeds: [],
  signatures: [],
  causes: [],
  aliases: {},
  recurrences: 0,
  quiet: false,
  fixed: [],
});

type RecordEntriesOptions = {
  state: ClassState;
  entries: readonly Entry[];
  run: string;
  context: Context;
};
/** Add a run's entries to a family's state; whether its body changes. */
const recordEntries = ({
  state,
  entries,
  run,
  context,
}: RecordEntriesOptions): boolean => {
  let changed = false;
  if (!state.runs.includes(run)) {
    state.runs.push(run);
    changed = true;
  }
  // A fingerprint failing now is not fixed, whether or not this run reopens.
  const seen = new Set(entries.map(({ row }) => row.fingerprint));
  const fixed = state.fixed.filter((fingerprint) => !seen.has(fingerprint));
  if (fixed.length !== state.fixed.length) {
    state.fixed = fixed;
    changed = true;
  }
  for (const { cause, row } of entries) {
    if (!state.causes.includes(cause.signature)) {
      state.causes.push(cause.signature);
      changed = true;
    }
    if (state.cause === undefined) {
      state.cause = cause;
      changed = true;
    }
    if (state.aliases[row.fingerprint] !== cause.signature) {
      state.aliases[row.fingerprint] = cause.signature;
      changed = true;
    }
  }
  const identities = new Map(state.seeds.map((row) => [rowIdentity(row), row]));
  for (const { row } of entries) {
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
  for (const fingerprint of new Set(
    entries.map((entry) => entry.fingerprint),
  )) {
    let tracked = state.signatures.find(
      (item) => item.fingerprint === fingerprint,
    );
    if (tracked === undefined) {
      tracked = { fingerprint, lanes: [] };
      state.signatures.push(tracked);
      changed = true;
    }
    if (context.trigger !== "scheduled") continue;
    const lane = tracked.lanes.find((item) => item.lane === context.lane);
    if (lane === undefined)
      tracked.lanes.push({ lane: context.lane, lastRun: run, cleanRuns: 0 });
    else {
      lane.lastRun = run;
      lane.cleanRuns = 0;
    }
  }
  return changed;
};

const TITLE_LIMIT = 240;

/** Whether one commit is in another's history, as git answers it. */
export type Ancestry = "ancestor" | "not-ancestor" | "unknown";

class AncestryError extends TaggedError("AncestryError")<{
  message: string;
}> {}

/**
 * `unknown` when the checkout lacks one of the commits (a shallow clone, or a
 * merge group's commit that is gone): then the run cannot be shown to predate
 * a fix, and a recurrence counts.
 */
const gitAncestry = async (
  ancestor: string,
  descendant: string,
): Promise<Ancestry> => {
  const result = Bun.spawn(
    ["git", "merge-base", "--is-ancestor", ancestor, descendant],
    { stdout: "ignore", stderr: "pipe" },
  );
  const [exitCode, stderr] = await Promise.all([
    result.exited,
    new Response(result.stderr).text(),
  ]);
  if (exitCode === 0) return "ancestor";
  if (exitCode === 1) return "not-ancestor";
  if (/Not a valid (?:commit name|object name)/u.test(stderr)) return "unknown";
  throw new AncestryError({
    message: stderr.trim() || "git merge-base --is-ancestor failed",
  });
};

export const AWAITING_TITLE = "Fuzz families awaiting an issue";
const AWAITING_MARKER = "fuzz-awaiting-families";
const AWAITING_STATE = /<!-- fuzz-awaiting-families (\[[^\n]*\]|[^\n]*?) -->/u;
const AWAITING_REPRO_LIMIT = 500;

/** A failure family the brake kept from opening an issue of its own. */
export type AwaitingFamily = {
  key: string;
  title: string;
  /** The newest fingerprints seen, as many as the body has room for. */
  fingerprints: string[];
  repro: string;
  firstSeenRun: string;
  lastSeenRun: string;
};

const isAwaitingFamily = (value: unknown): value is AwaitingFamily =>
  isRecord(value) &&
  typeof value["key"] === "string" &&
  typeof value["title"] === "string" &&
  Array.isArray(value["fingerprints"]) &&
  value["fingerprints"].every((item: unknown) => typeof item === "string") &&
  typeof value["repro"] === "string" &&
  typeof value["firstSeenRun"] === "string" &&
  typeof value["lastSeenRun"] === "string";

/** The standing issue of families awaiting one: it reports no family itself. */
export const isAwaitingIssue = (issue: Issue): boolean =>
  issue.body?.includes(`<!-- ${AWAITING_MARKER} `) === true;

/** The families a standing issue lists; state that is there but unreadable fails the run. */
const readAwaiting = ({ number, body }: Issue): AwaitingFamily[] => {
  const json = body?.match(AWAITING_STATE)?.at(1);
  const parsed =
    json === undefined ? null : Result.try((): unknown => JSON.parse(json));
  if (
    parsed === null ||
    parsed.isErr() ||
    !Array.isArray(parsed.value) ||
    !parsed.value.every(isAwaitingFamily)
  )
    throw new ClassStateError({
      message: `Issue #${number} has a malformed ${AWAITING_MARKER} list; restore it from the issue's edit history.`,
    });
  return parsed.value;
};

const renderAwaiting = (families: readonly AwaitingFamily[]): string =>
  [
    `Failure families with no issue of their own: new issues stopped at the brake of ${NEW_ISSUE_BRAKE} a day. A later run opens each one its issue, and it leaves this list.`,
    "",
    ...(families.length === 0
      ? ["No family is waiting."]
      : [
          "| Family | Fingerprints | One-line repro | First seen run | Last seen run |",
          "| --- | --- | --- | --- | --- |",
          ...families.map(
            (family) =>
              `| ${tableCell(family.title)} | ${family.fingerprints.join(", ")} | ${tableCell(family.repro)} | ${tableCell(family.firstSeenRun)} | ${tableCell(family.lastSeenRun)} |`,
          ),
        ]),
    "",
    `<!-- ${AWAITING_MARKER} ${JSON.stringify(families)
      .replaceAll("<", "\\u003c")
      .replaceAll(">", "\\u003e")} -->`,
  ].join("\n");

const AWAITING_COMPACTION_STEPS = [
  { repro: 200, fingerprints: 20 },
  { repro: 60, fingerprints: 5 },
  { repro: 0, fingerprints: 1 },
] as const;

export class AwaitingListError extends TaggedError("AwaitingListError")<{
  message: string;
}> {}

/**
 * A standing-issue body GitHub accepts: repros are clipped and only the
 * newest fingerprints kept, as `classBody` compacts rows. Every family keeps
 * its row; a list too long even so fails the run rather than hide one.
 */
const awaitingBody = (families: readonly AwaitingFamily[]): string => {
  let body = renderAwaiting(families);
  for (const step of AWAITING_COMPACTION_STEPS) {
    if (body.length <= CLASS_BODY_LIMIT) return body;
    body = renderAwaiting(
      families.map((family) => ({
        ...family,
        repro: clip(family.repro, step.repro),
        fingerprints: family.fingerprints.slice(-step.fingerprints),
      })),
    );
  }
  if (body.length <= CLASS_BODY_LIMIT) return body;
  throw new AwaitingListError({
    message: `${families.length} families wait for an issue, more than one issue body lists; find what floods the fuzz lanes before filing resumes.`,
  });
};

type UpdateAwaitingOptions = {
  store: IssueStore;
  issues: readonly Issue[];
  overflow: readonly AwaitingFamily[];
  /** Families with an open issue of their own after this run. */
  visible: ReadonlySet<string>;
  run: string;
};
/**
 * Add this run's overflow to the one standing issue and drop the families
 * that have an issue now. It is opened the first time and reopened whenever
 * it is closed while it still lists a family.
 */
const updateAwaiting = async ({
  store,
  issues,
  overflow,
  visible,
  run,
}: UpdateAwaitingOptions): Promise<number | null> => {
  const standing = lowestNumbered(issues.filter(isAwaitingIssue));
  if (standing === undefined && overflow.length === 0) return null;
  const families = new Map(
    (standing === undefined ? [] : readAwaiting(standing)).map((family) => [
      family.key,
      family,
    ]),
  );
  for (const family of overflow) {
    const known = families.get(family.key);
    families.set(
      family.key,
      known === undefined
        ? family
        : {
            ...known,
            fingerprints: [
              ...new Set([...known.fingerprints, ...family.fingerprints]),
            ],
            lastSeenRun: run,
          },
    );
  }
  const waiting = [...families.values()].filter(({ key }) => !visible.has(key));
  const body = awaitingBody(waiting);
  if (standing === undefined)
    return (await store.create(AWAITING_TITLE, body)).number;
  if (standing.state === "closed") {
    if (waiting.length === 0) return null;
    await store.reopen(
      standing.number,
      `Reopening: ${waiting.length} families still wait for an issue of their own (${run}).`,
    );
  }
  if (body !== standing.body) await store.edit(standing.number, body);
  return standing.number;
};

/**
 * File a run's findings by invariant family (`failureClass`): at most one
 * open issue per family. A family with an open issue gets rows there,
 * whatever root causes they have. One whose fix closed its issue within
 * `REOPEN_WITHIN_MS` reopens it: the fix did not hold. Any other opens a new
 * issue linking its latest closed one, within `NEW_ISSUE_BRAKE`; a family
 * past the brake is listed on the standing issue of families awaiting one.
 * Failures a closure without a fix listed stay closed.
 */
export const fileClasses = async ({
  findings,
  context,
  store,
  known,
  isAncestor = gitAncestry,
  awaiting,
  judged,
  countsClean = true,
}: FileClassesOptions): Promise<Filed[]> => {
  const run =
    context.runUrl ?? `${context.source}:${context.sha ?? context.date}`;
  const now = Date.parse(context.date);
  const filed = new Map<string, Set<string>>();
  const standings = new Map<string, JudgedFinding>();
  const file = (
    fingerprints: Iterable<string>,
    issue: number,
    standing: FindingStanding,
    listed: ReadonlySet<string> = new Set(),
  ): void => {
    for (const fingerprint of fingerprints) {
      standings.set(`${fingerprint} ${issue}`, {
        fingerprint,
        issue: `#${issue}`,
        standing,
        isListed: listed.has(fingerprint),
      });
      const references = filed.get(fingerprint) ?? new Set<string>();
      references.add(`#${issue}`);
      filed.set(fingerprint, references);
    }
  };
  const issues = await store.list();
  const families = new Map<string, FamilyGroup>();
  for (const finding of findings) {
    const fingerprint = finding.record.marker.fingerprint;
    const tracked =
      known.get(fingerprint) ??
      known.get(finding.record.marker.primary ?? fingerprint);
    if (tracked !== undefined) {
      filed.set(fingerprint, new Set([tracked]));
      standings.set(fingerprint, {
        fingerprint,
        issue: tracked,
        standing: "open",
        isListed: true,
      });
      continue;
    }
    for (const record of finding.records) {
      const signature = failureClass(
        record.marker.test,
        record.marker.assertion,
      );
      const family = families.get(signature.key) ?? { signature, entries: [] };
      families.set(signature.key, family);
      const replays =
        record.replays.length > 0 ? record.replays : [record.marker.repro];
      family.entries.push({
        fingerprint,
        cause: causeOfRecord(record),
        identities: [
          record.marker.fingerprint,
          ...(record.marker.primary === undefined
            ? []
            : [record.marker.primary]),
        ],
        row: {
          fingerprint: record.marker.fingerprint,
          fixture: signature.fixture,
          flow: record.marker.flow ?? signature.flow,
          mode: signature.mode,
          seed: record.marker.seed,
          path: record.marker.path,
          repro: replays.at(0) ?? record.marker.repro,
          replays: [...replays],
          evidence: [
            ...(record.marker.pin === undefined
              ? []
              : [
                  `Pin metadata: ${JSON.stringify({ seed: record.marker.seed, path: record.marker.pin.path, digest: record.marker.pin.digest })}`,
                  "Copy the exact counterexample from the Pin line in the run log.",
                ]),
            record.error,
            record.marker.diff ?? "",
            record.flow === undefined
              ? ""
              : JSON.stringify(record.flow).slice(0, 600),
          ].join("\n"),
          firstSeenRun: run,
        },
      });
    }
  }
  const familyOf = new Map(
    issues.map((issue) => [issue.number, familyOfIssue(issue)]),
  );
  // An issue that predates class markers also takes a family whose failure
  // it names by exact fingerprint.
  const belongs = (issue: Issue, { signature, entries }: FamilyGroup) =>
    (familyOf.get(issue.number) ?? familyOfIssue(issue)) === signature.key ||
    (markedKey(issue) === undefined &&
      legacyIdentity(issue).some((identity) =>
        entries.some(({ identities }) => identities.includes(identity)),
      ));
  const touched = new Set<number>();
  /** Families with an open issue of their own after this run. */
  const visible = new Set<string>();
  type AppendOptions = {
    issue: Issue;
    signature: FailureClass;
    entries: readonly Entry[];
    reopen: boolean;
  };
  const append = async ({
    issue,
    signature,
    entries,
    reopen,
  }: AppendOptions): Promise<void> => {
    const key = markedKey(issue) ?? signature.key;
    const previousState = readClassState(issue, key);
    const preserved = preservedBodyFields(issue.body);
    const state = previousState ?? emptyState(key);
    const wasQuiet = state.quiet;
    const listedBefore = new Set(listedFingerprints(state));
    // The fix closed every fingerprint listed so far; `recordEntries` takes
    // back those failing again, which need new evidence like the new ones.
    if (reopen)
      state.fixed = [
        ...new Set([...state.fixed, ...listedFingerprints(state)]),
      ];
    let changed = recordEntries({ state, entries, run, context });
    let { note } = preserved;
    if (reopen) {
      note = `Regressed: this family failed again in ${run} after its fix closed it; the fix did not hold it.`;
    } else if (wasQuiet) {
      note = `Regressed: this class recurred in ${run}.`;
    }
    // Seen again after it went quiet or after its fix: it recurred.
    if (reopen || wasQuiet) {
      state.recurrences += 1;
      state.quiet = false;
      changed = true;
    }
    if (reopen) {
      await store.reopen(
        issue.number,
        [
          `Reopening: this family failed again in ${run} after its fix closed it.`,
          "",
          `Recurring fingerprints: ${[...new Set(entries.map(({ row }) => `\`${row.fingerprint}\``))].join(", ")}`,
        ].join("\n"),
      );
    }
    if (changed) {
      const body = classBody({
        signature: { ...signature, key },
        state,
        note,
        legacyReport:
          previousState === null ? issue.body : preserved.legacyReport,
      });
      issue.body = body;
      await store.edit(issue.number, body);
    }
    if (wasQuiet) await store.label?.(issue.number, QUIET_LABEL.name, false);
    touched.add(issue.number);
    visible.add(signature.key);
    file(
      entries.map(({ fingerprint }) => fingerprint),
      issue.number,
      reopen ? "reopened" : "open",
      listedBefore,
    );
  };
  const pending: { family: FamilyGroup; previous: Issue | undefined }[] = [];
  for (const family of families.values()) {
    const { signature } = family;
    const matching = issues.filter((issue) => belongs(issue, family));
    const open = lowestNumbered(
      matching.filter(({ state }) => state === "open"),
    );
    if (open !== undefined) {
      // oxlint-disable-next-line no-await-in-loop -- one family at a time
      await append({
        issue: open,
        signature,
        entries: family.entries,
        reopen: false,
      });
      continue;
    }
    const closed = matching
      .filter((issue): issue is ClosedIssue => issue.state === "closed")
      .map((issue) => ({ issue, covered: coveredFingerprints(issue) }));
    const entries = family.entries.filter(({ fingerprint, row }) => {
      const cover = closed.find(({ covered }) => covered.has(row.fingerprint));
      if (cover === undefined) return true;
      file([fingerprint], cover.issue.number, "closed", cover.covered);
      return false;
    });
    if (entries.length === 0) continue;
    const latest = latestClosed(closed.map(({ issue }) => issue));
    const fixedRecently =
      latest?.state === "closed" &&
      latest.disposition.type === "fixed" &&
      now - Date.parse(latest.closedAt ?? "") < REOPEN_WITHIN_MS;
    if (latest === undefined || !fixedRecently) {
      pending.push({ family: { signature, entries }, previous: latest });
      continue;
    }
    // A run of a commit without the fix saw what the fix removed.
    // oxlint-disable-next-line no-await-in-loop -- one family at a time
    const closing = (await store.closingCommit?.(latest.number)) ?? null;
    if (
      closing !== null &&
      context.sha !== null &&
      // oxlint-disable-next-line no-await-in-loop -- one family at a time
      (await isAncestor(closing, context.sha)) === "not-ancestor"
    ) {
      file(
        entries.map(({ fingerprint }) => fingerprint),
        latest.number,
        "closed",
      );
      continue;
    }
    // oxlint-disable-next-line no-await-in-loop -- one family at a time
    await append({ issue: latest, signature, entries, reopen: true });
  }
  let listed = issues;
  const overflow: AwaitingFamily[] = [];
  const waiting: string[] = [];
  if (pending.length > 0) {
    // Read again: other lanes' runs may have opened issues since the list.
    listed = await store.list();
    const since = now - NEW_ISSUE_WINDOW_MS;
    const openedLately = listed.filter(
      (issue) => !isAwaitingIssue(issue) && Date.parse(issue.createdAt) > since,
    ).length;
    const budget = Math.max(0, NEW_ISSUE_BRAKE - openedLately);
    // The families seen most get the issues the brake allows.
    const ranked = pending.toSorted(
      (a, b) =>
        b.family.entries.length - a.family.entries.length ||
        Number(a.family.signature.key > b.family.signature.key) -
          Number(a.family.signature.key < b.family.signature.key),
    );
    let created = 0;
    for (const { family, previous } of ranked) {
      const fingerprints = family.entries.map(({ fingerprint }) => fingerprint);
      // Another run opened or reopened this family's issue since the first
      // read: rows go there, and no second issue opens.
      const opened = lowestNumbered(
        listed.filter(
          (issue) => issue.state === "open" && belongs(issue, family),
        ),
      );
      if (opened !== undefined) {
        // oxlint-disable-next-line no-await-in-loop -- one family at a time
        await append({
          issue: opened,
          signature: family.signature,
          entries: family.entries,
          reopen: false,
        });
        continue;
      }
      if (created >= budget) {
        waiting.push(...fingerprints);
        overflow.push({
          key: family.signature.key,
          title: family.signature.title,
          fingerprints: [
            ...new Set(family.entries.map(({ row }) => row.fingerprint)),
          ],
          repro: clip(
            family.entries.at(0)?.row.repro ?? "",
            AWAITING_REPRO_LIMIT,
          ),
          firstSeenRun: run,
          lastSeenRun: run,
        });
        continue;
      }
      const state = emptyState(family.signature.key);
      recordEntries({ state, entries: family.entries, run, context });
      const body = classBody({
        signature: family.signature,
        state,
        note:
          previous === undefined
            ? null
            : `Previous occurrence: #${previous.number}.`,
        legacyReport: null,
      });
      const { title } = family.signature;
      // oxlint-disable-next-line no-await-in-loop -- issues open in rank order
      const issue = await store.create(
        title.length > TITLE_LIMIT
          ? `${title.slice(0, TITLE_LIMIT - 1)}…`
          : title,
        body,
      );
      created += 1;
      visible.add(family.signature.key);
      file(fingerprints, issue.number, "opened");
    }
  }
  for (const issue of listed) {
    if (issue.state !== "open") continue;
    const family = familyOf.get(issue.number) ?? familyOfIssue(issue);
    if (family !== undefined) visible.add(family);
  }
  // The summary first: it lists them even if the standing issue cannot.
  if (overflow.length > 0) awaiting?.(overflow);
  const standing = await updateAwaiting({
    store,
    issues: listed,
    overflow,
    visible,
    run,
  });
  if (overflow.length > 0) {
    if (standing === null)
      return panic("Families past the brake have no standing issue");
    file(waiting, standing, "awaiting");
  }
  judged?.([...standings.values()]);
  // Clean runs never close an issue: a class that stops showing up is quiet,
  // not fixed. It closes only through a fix that pins its counterexample.
  if (context.trigger === "scheduled" && countsClean) {
    for (const issue of issues) {
      if (issue.state !== "open" || touched.has(issue.number)) continue;
      const key = markedKey(issue);
      if (key === undefined) continue;
      const state = readClassState(issue, key);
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
