import { panic, Result } from "better-result";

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
 * Why a closed issue was closed, from GitHub's close reason. Nothing reopens:
 * a failure of a family whose issue is closed opens a new issue that links
 * it. A `superseded` (not planned) or `duplicate` closure keeps the exact
 * failures it listed closed.
 */
export type ClosedIssueDisposition =
  { type: "fixed" } | { type: "superseded" } | { type: "duplicate" };

type IssueFields = {
  number: number;
  title: string;
  body: string | null;
  /** ISO time GitHub opened it; the daily cap counts these. */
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
};
const STATE_MARKER = "fuzz-class-state";
/**
 * New issues every lane together may open in `NEW_ISSUE_WINDOW_MS`, counted
 * from the issues' own creation times when a run files: each lane reports
 * through the `fuzz-failure-issues` concurrency group, one run at a time.
 */
export const DAILY_NEW_ISSUES = 3;
export const NEW_ISSUE_WINDOW_MS = 24 * 60 * 60 * 1_000;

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
    const symptom = readClassState(issue.body, key)?.symptom;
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
    "One issue per invariant family: new signatures and seeds of it are added here as rows. Closes only through a merged fix that pins a minimized counterexample by value with its digest and passes fresh seeds of its property; a failure after that opens a new issue linking this one.",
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
const coveredFingerprints = (issue: ClosedIssue): Set<unknown> => {
  if (
    !closedWithoutFix(issue) ||
    issue.body?.includes(LEGACY_RECORDED_NOTE) === true
  )
    return new Set();
  const key = markedKey(issue);
  return new Set<unknown>([
    legacyState(issue)?.["fingerprint"],
    ...(key === undefined
      ? []
      : (readClassState(issue.body, key)?.seeds ?? [])
    ).map(({ fingerprint }) => fingerprint),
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

/** Every issue's class state, read without knowing its key. */
export const stateOfIssue = (issue: Issue): ClassState | null => {
  const key = markedKey(issue);
  return key === undefined ? null : readClassState(issue.body, key);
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

type FileClassesOptions = {
  findings: readonly Finding[];
  context: Context;
  store: Omit<IssueStore, "reopen">;
  known: ReadonlyMap<string, string>;
  /** New issues all lanes together may open in a window (`DAILY_NEW_ISSUES`). */
  dailyCap?: number;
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

/**
 * File a run's findings by invariant family (`failureClass`): at most one
 * open issue per family. A family with an open issue gets rows there,
 * whatever root causes they have. One without opens a new issue that links
 * its latest closed one; nothing reopens. Failures a closure without a fix
 * listed stay closed. New issues count against `dailyCap`, read from the
 * issues' creation times; a family beyond it is filed by a later run.
 */
export const fileClasses = async ({
  findings,
  context,
  store,
  known,
  dailyCap = DAILY_NEW_ISSUES,
  countsClean = true,
}: FileClassesOptions): Promise<Filed[]> => {
  const run =
    context.runUrl ?? `${context.source}:${context.sha ?? context.date}`;
  const filed = new Map<string, Set<string>>();
  const file = (fingerprints: Iterable<string>, issue: number | null): void => {
    for (const fingerprint of fingerprints) {
      const references = filed.get(fingerprint) ?? new Set<string>();
      if (issue !== null) references.add(`#${issue}`);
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
    familyOf.get(issue.number) === signature.key ||
    (markedKey(issue) === undefined &&
      legacyIdentity(issue).some((identity) =>
        entries.some(({ identities }) => identities.includes(identity)),
      ));
  const touched = new Set<number>();
  const pending: { family: FamilyGroup; previous: Issue | undefined }[] = [];
  for (const family of families.values()) {
    const matching = issues.filter((issue) => belongs(issue, family));
    const open = lowestNumbered(
      matching.filter(({ state }) => state === "open"),
    );
    const fingerprints = family.entries.map(({ fingerprint }) => fingerprint);
    if (open !== undefined) {
      const key = markedKey(open) ?? family.signature.key;
      const previousState = readClassState(open.body, key);
      const preserved = preservedBodyFields(open.body);
      const state = previousState ?? emptyState(key);
      const wasQuiet = state.quiet;
      let changed = recordEntries({
        state,
        entries: family.entries,
        run,
        context,
      });
      // Seen again after it went quiet: it recurred.
      if (wasQuiet) {
        state.recurrences += 1;
        state.quiet = false;
        changed = true;
      }
      if (changed) {
        const body = classBody({
          signature: { ...family.signature, key },
          state,
          note: wasQuiet
            ? `Regressed: this class recurred in ${run}.`
            : preserved.note,
          legacyReport:
            previousState === null ? open.body : preserved.legacyReport,
        });
        open.body = body;
        await store.edit(open.number, body);
      }
      if (wasQuiet) await store.label?.(open.number, QUIET_LABEL.name, false);
      touched.add(open.number);
      file(fingerprints, open.number);
      continue;
    }
    const closed = matching
      .filter((issue): issue is ClosedIssue => issue.state === "closed")
      .map((issue) => ({ issue, covered: coveredFingerprints(issue) }));
    const entries = family.entries.filter(({ fingerprint, row }) => {
      const cover = closed.find(({ covered }) => covered.has(row.fingerprint));
      if (cover === undefined) return true;
      file([fingerprint], cover.issue.number);
      return false;
    });
    if (entries.length === 0) continue;
    pending.push({
      family: { signature: family.signature, entries },
      previous: latestClosed(closed.map(({ issue }) => issue)),
    });
  }
  if (pending.length > 0) {
    // Read again: other lanes' runs may have opened issues since the list.
    const since = Date.parse(context.date) - NEW_ISSUE_WINDOW_MS;
    const opened = (await store.list()).filter(
      ({ createdAt }) => Date.parse(createdAt) > since,
    ).length;
    const budget = Math.max(0, dailyCap - opened);
    // The families seen most get the issues the cap allows.
    const ranked = pending.toSorted(
      (a, b) =>
        b.family.entries.length - a.family.entries.length ||
        Number(a.family.signature.key > b.family.signature.key) -
          Number(a.family.signature.key < b.family.signature.key),
    );
    for (const [index, { family, previous }] of ranked.entries()) {
      const fingerprints = family.entries.map(({ fingerprint }) => fingerprint);
      if (index >= budget) {
        file(fingerprints, null);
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
      file(fingerprints, issue.number);
    }
  }
  // Clean runs never close an issue: a class that stops showing up is quiet,
  // not fixed. It closes only through a fix that pins its counterexample.
  if (context.trigger === "scheduled" && countsClean) {
    for (const issue of issues) {
      if (issue.state !== "open" || touched.has(issue.number)) continue;
      const key = markedKey(issue);
      if (key === undefined) continue;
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
  // A finding with no reference waits for a later run's share of the cap.
  return [...filed].flatMap(([fingerprint, references]): Filed[] =>
    references.size === 0
      ? [{ fingerprint, issue: null }]
      : [...references].map((issue) => ({ fingerprint, issue })),
  );
};
