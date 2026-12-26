#!/usr/bin/env bun
/**
 * Keep one GitHub issue per scheduled workflow that is red or no longer runs.
 *
 * The workflows are those of the committed tree with an `on.schedule`, so a
 * new one is covered by being there. For each, its scheduled runs on main are
 * read from the API and judged:
 *
 * - The latest run with a verdict failed: its issue is opened, updated, or
 *   reopened when it had been closed.
 * - It failed only by findings the fuzz reporter filed (FILED_STEPS) and an
 *   issue names the run: those issues track it, so there is none here.
 * - It passed: the issue is closed.
 * - No run reached a verdict through two scheduled starts and a grace period:
 *   the workflow stopped. A run over its time limit ends as cancelled, so a
 *   job that always runs out of time is found here too.
 *
 * A cancelled run is no verdict. Issues are public, so a body names the
 * workflow, its runs, jobs and steps, and never quotes a log.
 *
 * Everything is read before anything is written: a failed read changes nothing.
 *
 * Usage: bun scripts/scheduled-jobs.ts [--dry-run]
 */

import { panic, TaggedError } from "better-result";
import path from "node:path";

import {
  githubIssueStore,
  type IssueContent,
  LABEL as FUZZ_LABEL,
  type Label,
  parseIssuePages,
  writeSummary,
} from "./fuzz-failure-issues";
import type { Issue } from "./fuzz-issue-classes";
import { gh } from "./lib/gh";
import { committedWorkflows } from "./workflow-durations";

export const SCHEDULED_LABEL: Label = {
  name: "scheduled-job",
  color: "d93f0b",
  description: "A scheduled workflow that fails or no longer runs",
};

/**
 * Steps that fail only over findings the fuzz reporter files. A step missing
 * here gets an issue, so leaving one out is loud and naming one too many is
 * not: name no step that can fail for another reason without filing it.
 */
export const FILED_STEPS: ReadonlySet<string> = new Set([
  "Fail on findings no open issue tracked",
  "Run long flow with a fresh reproducible seed",
]);

/** Issues opened or reopened by one run; the rest wait and are listed. */
export const MAX_RAISED = 5;
const RUNS_READ = 50;
const MAX_LISTED_JOBS = 20;
/** Scheduled runs start late, and the longest takes four hours. */
const GRACE_MS = 6 * 60 * 60 * 1000;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

class ScheduledJobsError extends TaggedError("ScheduledJobsError")<{
  message: string;
}> {}

const invalid = (what: string): ScheduledJobsError =>
  new ScheduledJobsError({ message: `Invalid GitHub response: ${what}` });

const text = (value: unknown, what: string): string => {
  if (typeof value !== "string") throw invalid(what);
  return value;
};

const instant = (value: unknown, what: string): string => {
  const at = text(value, what);
  if (Number.isNaN(Date.parse(at))) throw invalid(what);
  return at;
};

const list = (value: unknown, key: string): unknown[] => {
  const items = isRecord(value) ? value[key] : undefined;
  if (!Array.isArray(items)) throw invalid(key);
  return items;
};

export type ScheduledWorkflow = {
  /** The file's name, such as `nightly-corpus-pdf.yml`. */
  file: string;
  name: string;
  crons: readonly string[];
};

export const scheduledWorkflows = (
  workflows: ReadonlyMap<string, unknown>,
): ScheduledWorkflow[] =>
  [...workflows].flatMap(([location, workflow]) => {
    if (!isRecord(workflow) || !isRecord(workflow["on"])) return [];
    const schedule = workflow["on"]["schedule"];
    if (!Array.isArray(schedule)) return [];
    const crons = schedule.map((entry: unknown) =>
      isRecord(entry) && typeof entry["cron"] === "string"
        ? entry["cron"]
        : panic(`${location} has a schedule without a cron`),
    );
    const file = path.basename(location);
    const name = workflow["name"];
    return [{ file, name: typeof name === "string" ? name : file, crons }];
  });

export type Run = {
  id: number;
  url: string;
  conclusion: string;
  createdAt: string;
};

/** The completed runs of a response, newest first. */
export const parseRuns = (value: unknown): Run[] =>
  list(value, "workflow_runs")
    .map((run) => {
      if (!isRecord(run) || !Number.isSafeInteger(run["id"]))
        throw invalid("run");
      return {
        id: Number(run["id"]),
        url: text(run["html_url"], "run url"),
        conclusion: text(run["conclusion"], "run conclusion"),
        createdAt: instant(run["created_at"], "run date"),
      };
    })
    .toSorted((left, right) => right.id - left.id);

export type FailedJob = {
  name: string;
  conclusion: string;
  steps: readonly string[];
};

const PASSED: ReadonlySet<string> = new Set(["success", "skipped", "neutral"]);

/** The jobs of a run that did not pass, each with the steps that failed. */
export const parseFailedJobs = (value: unknown): FailedJob[] =>
  list(value, "jobs").flatMap((job) => {
    if (!isRecord(job)) throw invalid("job");
    const conclusion = text(job["conclusion"], "job conclusion");
    if (PASSED.has(conclusion)) return [];
    const steps = Array.isArray(job["steps"]) ? job["steps"] : [];
    return [
      {
        name: text(job["name"], "job name"),
        conclusion,
        steps: steps.flatMap((step: unknown) =>
          isRecord(step) && step["conclusion"] === "failure"
            ? [text(step["name"], "step name")]
            : [],
        ),
      },
    ];
  });

export type Verdict =
  | { type: "passing"; run: Run }
  | {
      type: "failing";
      run: Run;
      /** The first run of the unbroken row of failures. */
      since: Run;
      count: number;
      /** Whether the row may reach back past the runs that were read. */
      isOpenEnded: boolean;
      jobs: readonly FailedJob[];
    }
  /** Failed only by findings with an issue of their own. */
  | { type: "filed"; run: Run }
  | {
      type: "stopped";
      last: Run | null;
      unfinished: readonly Run[];
      state: string;
    }
  /** Nothing to go by yet, such as a workflow added today. */
  | { type: "pending" };

const FAILED: ReadonlySet<string> = new Set([
  "failure",
  "timed_out",
  "startup_failure",
]);
const hasVerdict = ({ conclusion }: Run): boolean =>
  conclusion === "success" || FAILED.has(conclusion);

/** When a workflow last seen at `from` counts as stopped: two starts later, and the grace period. */
export const stoppedAfter = (crons: readonly string[], from: Date): Date => {
  const next = (after: Date): Date => {
    const starts = crons.flatMap((cron) => {
      const start = Bun.cron.parse(cron, after, { tz: "UTC" });
      return start === null ? [] : [start.getTime()];
    });
    if (starts.length === 0) panic(`No start in ${crons.join(", ")}`);
    return new Date(Math.min(...starts));
  };
  return new Date(next(next(from)).getTime() + GRACE_MS);
};

/** What the API is asked for; every call only reads. */
export type Reader = {
  /** Each workflow's state, by file name. */
  states: () => Promise<ReadonlyMap<string, string>>;
  runs: (file: string) => Promise<Run[]>;
  failedJobs: (run: Run) => Promise<FailedJob[]>;
  /** When the workflow's file last changed on main. */
  changedAt: (file: string) => Promise<string>;
  /** The bodies of the fuzz reporter's issues touched since `since`. */
  filedSince: (since: string) => Promise<string[]>;
};

const isFiled = async (
  run: Run,
  jobs: readonly FailedJob[],
  read: Reader,
): Promise<boolean> => {
  const isOnlyFindings =
    jobs.length > 0 &&
    jobs.every(
      ({ conclusion, steps }) =>
        conclusion === "failure" &&
        steps.length > 0 &&
        steps.every((step) => FILED_STEPS.has(step)),
    );
  if (!isOnlyFindings) return false;
  const named = new RegExp(`/actions/runs/${run.id}(?!\\d)`, "u");
  return (await read.filedSince(run.createdAt)).some((body) =>
    named.test(body),
  );
};

export const judge = async (
  { file, crons }: ScheduledWorkflow,
  { state, read, now }: { state: string; read: Reader; now: Date },
): Promise<Verdict> => {
  const runs = await read.runs(file);
  const decided = runs.filter(hasVerdict);
  const run = decided.at(0);
  const seen = run?.createdAt ?? (await read.changedAt(file));
  if (now > stoppedAfter(crons, new Date(seen)))
    return {
      type: "stopped",
      last: run ?? null,
      unfinished: run === undefined ? runs : runs.slice(0, runs.indexOf(run)),
      state,
    };
  if (run === undefined) return { type: "pending" };
  if (run.conclusion === "success") return { type: "passing", run };
  const jobs = await read.failedJobs(run);
  if (await isFiled(run, jobs, read)) return { type: "filed", run };
  const passed = decided.findIndex(
    ({ conclusion }) => conclusion === "success",
  );
  const row = passed < 0 ? decided : decided.slice(0, passed);
  return {
    type: "failing",
    run,
    since: row.at(-1) ?? run,
    count: row.length,
    isOpenEnded: passed < 0 && runs.length >= RUNS_READ,
    jobs,
  };
};

/** Names come from the API: inert text on one line, so none can break the body or mention anyone. */
const code = (value: string): string =>
  `\`${value
    .replaceAll(/[`\s\p{Cc}]+/gu, " ")
    .trim()
    .slice(0, 120)}\``;
const day = (at: string): string => new Date(at).toISOString().slice(0, 10);
const linked = ({ id, url, createdAt }: Run): string =>
  `[run ${id}](${url}) of ${day(createdAt)}`;

type Raised = Extract<Verdict, { type: "failing" | "stopped" }>;
type Settled = Exclude<Verdict, { type: "failing" | "stopped" | "pending" }>;

const MARKER = /<!-- scheduled-job: (\S+) state=(\S+) run=(\S+) -->/u;
type Mark = { file: string; state: string; run: string };
const markOf = ({ body }: Issue): Mark | null => {
  const [, file, state, run] = MARKER.exec(body ?? "") ?? [];
  return file === undefined || state === undefined || run === undefined
    ? null
    : { file, state, run };
};

const runOf = (verdict: Raised | Settled): string => {
  const run = verdict.type === "stopped" ? verdict.last : verdict.run;
  return run === null ? "none" : String(run.id);
};

const FOOTER =
  "This text is replaced at every check, and the issue closes itself once a scheduled run passes. Comments stay.";

const contentOf = (
  { file, name }: ScheduledWorkflow,
  verdict: Raised | Settled,
  lines: readonly string[],
): IssueContent => ({
  title: `Scheduled job ${verdict.type === "stopped" ? "no longer runs" : "fails"}: ${name}`,
  body: [
    `<!-- scheduled-job: ${file} state=${verdict.type} run=${runOf(verdict)} -->`,
    `Workflow: ${code(name)}, \`.github/workflows/${file}\``,
    "",
    ...lines,
    "",
    FOOTER,
    "",
  ].join("\n"),
});

const jobLines = (jobs: readonly FailedJob[]): string[] => {
  if (jobs.length === 0) return ["- The run failed before any job started."];
  const lines = jobs
    .slice(0, MAX_LISTED_JOBS)
    .map(({ name, conclusion, steps }) =>
      steps.length === 0
        ? `- ${code(name)}: ${code(conclusion)}, no failed step`
        : `- ${code(name)}: ${steps.map(code).join(", ")}`,
    );
  const rest = jobs.length - lines.length;
  return rest > 0 ? [...lines, `- and ${rest} more`] : lines;
};

const raisedLines = (verdict: Raised): string[] => {
  switch (verdict.type) {
    case "failing": {
      const { run, since, count, isOpenEnded, jobs } = verdict;
      return [
        `The latest scheduled run failed: ${linked(run)}.`,
        `Failed in a row: ${isOpenEnded ? "at least " : ""}${count}, since ${linked(since)}.`,
        "",
        "Failed jobs and steps:",
        ...jobLines(jobs),
      ];
    }
    case "stopped": {
      const { last, unfinished, state } = verdict;
      const [latest] = unfinished;
      return [
        last === null
          ? "No scheduled run has finished yet, although several were due."
          : `No scheduled run has finished since ${linked(last)}, although several were due.`,
        latest === undefined
          ? "No run was started."
          : `Runs cancelled or stopped at their time limit since: ${unfinished.length}, the latest ${linked(latest)}.`,
        ...(state === "active"
          ? []
          : [`GitHub lists the workflow as ${code(state)}.`]),
      ];
    }
    default:
      verdict satisfies never;
      return panic("Unknown verdict", { verdict });
  }
};

export type Action =
  | { type: "create"; content: IssueContent }
  | { type: "update"; number: number; content: IssueContent }
  | { type: "reopen"; number: number; content: IssueContent }
  | { type: "close"; number: number; content: IssueContent };

export type Plan = {
  actions: readonly Action[];
  /** Issues over the limit, by title; the next run raises them. */
  waiting: readonly string[];
};

const settledLines = (verdict: Settled): string[] => [
  verdict.type === "passing"
    ? `Passes again: ${linked(verdict.run)}.`
    : `The latest run, ${linked(verdict.run)}, failed only by findings that have their own issues.`,
];

const raise = (
  workflow: ScheduledWorkflow,
  verdict: Raised,
  issue: Issue | undefined,
): Action[] => {
  const content = contentOf(workflow, verdict, raisedLines(verdict));
  if (issue === undefined) return [{ type: "create", content }];
  const { number } = issue;
  if (issue.state === "open")
    return issue.title === content.title && issue.body === content.body
      ? []
      : [{ type: "update", number, content }];
  // Closed by hand over this very run: it stays closed until there is news.
  const mark = markOf(issue);
  return mark?.state === verdict.type && mark.run === runOf(verdict)
    ? []
    : [{ type: "reopen", number, content }];
};

export const plan = (
  judged: readonly { workflow: ScheduledWorkflow; verdict: Verdict }[],
  issues: readonly Issue[],
): Plan => {
  const byFile = new Map<string, Issue>();
  // The oldest issue of a workflow, an open one first.
  for (const issue of issues.toSorted(
    (left, right) =>
      Number(left.state === "closed") - Number(right.state === "closed") ||
      left.number - right.number,
  )) {
    const mark = markOf(issue);
    if (mark !== null && !byFile.has(mark.file)) byFile.set(mark.file, issue);
  }
  const all = judged.flatMap(({ workflow, verdict }): Action[] => {
    const issue = byFile.get(workflow.file);
    switch (verdict.type) {
      case "failing":
      case "stopped":
        return raise(workflow, verdict, issue);
      case "passing":
      case "filed":
        return issue?.state === "open"
          ? [
              {
                type: "close",
                number: issue.number,
                content: contentOf(workflow, verdict, settledLines(verdict)),
              },
            ]
          : [];
      case "pending":
        return [];
      default:
        verdict satisfies never;
        return panic("Unknown verdict", { verdict });
    }
  });
  const known = new Set(judged.map(({ workflow }) => workflow.file));
  const retired = [...byFile].flatMap(([file, issue]): Action[] =>
    known.has(file) || issue.state === "closed"
      ? []
      : [
          {
            type: "close",
            number: issue.number,
            content: {
              title: issue.title,
              body: `<!-- scheduled-job: ${file} state=retired run=none -->\n\`.github/workflows/${file}\` no longer has a schedule.\n`,
            },
          },
        ],
  );
  const isRaise = ({ type }: Action) => type === "create" || type === "reopen";
  const raises = all.filter(isRaise);
  return {
    actions: [
      ...retired,
      ...all.filter((action) => !isRaise(action)),
      ...raises.slice(0, MAX_RAISED),
    ],
    waiting: raises.slice(MAX_RAISED).map(({ content }) => content.title),
  };
};

export type IssueStoreWrites = Pick<
  ReturnType<typeof githubIssueStore>,
  "create" | "edit" | "reopen" | "close"
>;

const apply = async (
  action: Action,
  store: IssueStoreWrites,
): Promise<void> => {
  switch (action.type) {
    case "create":
      await store.create(action.content.title, action.content.body);
      return;
    case "update":
      await store.edit(action.number, action.content);
      return;
    case "reopen":
      await store.edit(action.number, action.content);
      await store.reopen(action.number);
      return;
    case "close":
      await store.edit(action.number, action.content);
      await store.close(action.number, "completed");
      return;
    default:
      action satisfies never;
      panic("Unknown action", { action });
  }
};

export type CheckOptions = {
  workflows: readonly ScheduledWorkflow[];
  read: Reader;
  issues: () => Promise<Issue[]>;
  now: Date;
};

/** What a check would change; it only reads. */
export const check = async ({
  workflows,
  read,
  issues,
  now,
}: CheckOptions): Promise<Plan> => {
  const states = await read.states();
  const judged: { workflow: ScheduledWorkflow; verdict: Verdict }[] = [];
  for (const workflow of workflows) {
    const state = states.get(workflow.file);
    judged.push({
      workflow,
      verdict:
        // GitHub has not registered a file merged a moment ago.
        state === undefined
          ? { type: "pending" }
          : // oxlint-disable-next-line no-await-in-loop -- a few calls each, kept off the rate limit
            await judge(workflow, { state, read, now }),
    });
  }
  return plan(judged, await issues());
};

export const sync = async (
  options: CheckOptions & { store: IssueStoreWrites },
): Promise<Plan> => {
  const planned = await check(options);
  for (const action of planned.actions) {
    // oxlint-disable-next-line no-await-in-loop -- writes follow each other
    await apply(action, options.store);
  }
  return planned;
};

export const summaryOf = ({ actions, waiting }: Plan): string =>
  [
    "### Scheduled jobs",
    "",
    ...(actions.length === 0 ? ["- nothing to change"] : []),
    ...actions.map(
      (action) =>
        `- ${action.type}${action.type === "create" ? "" : ` #${action.number}`}: ${action.content.title}`,
    ),
    ...waiting.map((title) => `- over the limit, waits: ${title}`),
    "",
  ].join("\n");

/** The parsed response of a read below `repos/{owner}/{repo}/`. */
export type Get = (endpoint: string) => Promise<unknown>;

const getWithGh: Get = async (endpoint) =>
  JSON.parse(await gh(["api", `repos/{owner}/{repo}/${endpoint}`]));

const PAGE_SIZE = 100;
/** Every page of a listing; `endpoint` ends where its next parameter goes. */
const pagesOf = async (get: Get, endpoint: string): Promise<unknown[]> => {
  const pages: unknown[] = [];
  for (let page = 1; ; page += 1) {
    // oxlint-disable-next-line no-await-in-loop -- pages follow each other
    const response = await get(`${endpoint}per_page=${PAGE_SIZE}&page=${page}`);
    pages.push(response);
    const items = isRecord(response)
      ? Object.values(response).find(Array.isArray)
      : response;
    if (!Array.isArray(items) || items.length < PAGE_SIZE) return pages;
  }
};

export const githubReader = (get: Get = getWithGh): Reader => ({
  states: async () =>
    new Map(
      (await pagesOf(get, "actions/workflows?"))
        .flatMap((page) => list(page, "workflows"))
        .map((workflow) => {
          if (!isRecord(workflow)) throw invalid("workflow");
          return [
            path.basename(text(workflow["path"], "workflow path")),
            text(workflow["state"], "workflow state"),
          ];
        }),
    ),
  runs: async (file) =>
    parseRuns(
      await get(
        `actions/workflows/${file}/runs?event=schedule&branch=main&status=completed&per_page=${RUNS_READ}`,
      ),
    ),
  failedJobs: async ({ id }) =>
    (await pagesOf(get, `actions/runs/${id}/jobs?`))
      .flatMap(parseFailedJobs)
      .toSorted((left, right) => left.name.localeCompare(right.name, "en")),
  changedAt: async (file) => {
    const commits = await get(
      `commits?path=.github/workflows/${file}&per_page=1`,
    );
    const [latest]: unknown[] = Array.isArray(commits) ? commits : [];
    const commit = isRecord(latest) ? latest["commit"] : undefined;
    const committer = isRecord(commit) ? commit["committer"] : undefined;
    return instant(
      isRecord(committer) ? committer["date"] : undefined,
      "commit date",
    );
  },
  filedSince: async (since) =>
    parseIssuePages(
      await pagesOf(
        get,
        `issues?state=all&labels=${FUZZ_LABEL.name}&since=${since}&`,
      ),
    ).map(({ body }) => body ?? ""),
});

const main = async (): Promise<void> => {
  const store = githubIssueStore(SCHEDULED_LABEL);
  const options: CheckOptions = {
    workflows: scheduledWorkflows(committedWorkflows()),
    read: githubReader(),
    issues: store.list,
    now: new Date(),
  };
  if (!process.argv.includes("--dry-run")) {
    writeSummary(summaryOf(await sync({ ...options, store })));
    return;
  }
  const planned = await check(options);
  for (const { type, content } of planned.actions)
    console.log(`=== ${type}: ${content.title}\n${content.body}`);
  console.log(summaryOf(planned));
};

if (import.meta.main) await main();
