#!/usr/bin/env bun
/**
 * File confirmed triage buckets as GitHub issues, at most K per run.
 *
 *   bun scripts/fuzz-file-buckets.ts findings.jsonl [--max 5] [--confirm 2] [--apply]
 *
 * Dry run by default: prints what it would file. A bucket is filed once, as one
 * issue keyed by its root-cause signature (the reporter's own format, so later
 * nightly sightings update the same issue); a bucket an issue already tracks is
 * skipped, and unconfirmed buckets are never filed. Existing issues are never
 * edited, closed or reopened here.
 */
import type { Context, Finding } from "./fuzz-failure-issues";
import { githubIssueStore, LABEL, RUN_TRIGGER } from "./fuzz-failure-issues";
import {
  causesTrackedBy,
  fileClasses,
  type Issue,
  type IssueStore,
} from "./fuzz-issue-classes";
import { type Bucket, bucketRecords, readTriageRecords } from "./fuzz-triage";

export const DEFAULT_MAX_FILED = 5;

export type FilePlan = {
  file: Bucket[];
  tracked: { bucket: Bucket; issue: number }[];
  unconfirmed: Bucket[];
  /** Confirmed and untracked, beyond this run's cap: the next run's. */
  deferred: Bucket[];
};

export const planFiling = (
  buckets: readonly Bucket[],
  issues: readonly Issue[],
  max = DEFAULT_MAX_FILED,
): FilePlan => {
  const tracked = causesTrackedBy(issues);
  const plan: FilePlan = {
    file: [],
    tracked: [],
    unconfirmed: [],
    deferred: [],
  };
  for (const bucket of buckets) {
    const issue = tracked.get(bucket.signature);
    if (issue !== undefined) plan.tracked.push({ bucket, issue });
    else if (!bucket.confirmed) plan.unconfirmed.push(bucket);
    else if (plan.file.length < max) plan.file.push(bucket);
    else plan.deferred.push(bucket);
  }
  return plan;
};

/** One finding per bucket: every distinct case of it, smallest first. */
export const bucketFinding = (bucket: Bucket): Finding => {
  const records = [
    bucket.smallest.record,
    ...bucket.records
      .filter((record) => record !== bucket.smallest)
      .map(({ record }) => record),
  ];
  return {
    record: bucket.smallest.record,
    seeds: [...new Set(records.map(({ marker }) => marker.seed))],
    records,
  };
};

/** File `plan.file` into `store` (only creates: every planned bucket is untracked). */
export const fileBuckets = async (
  plan: FilePlan,
  store: IssueStore,
  context: Context,
): Promise<string[]> => {
  if (plan.file.length === 0) return [];
  const filed = await fileClasses({
    findings: plan.file.map(bucketFinding),
    context,
    store,
    known: new Map(),
    maxNewIssues: plan.file.length,
    countsClean: false,
    adoptLegacy: false,
  });
  return [...new Set(filed.map(({ issue }) => issue))];
};

const dryRunStore = (issues: readonly Issue[]): IssueStore => {
  let next = Math.max(0, ...issues.map(({ number }) => number)) + 1;
  return {
    list: () => Promise.resolve([...issues]),
    create: (title, body) => {
      console.log(`=== would file: ${title}\n${body}\n`);
      const issue: Issue = {
        number: next,
        title,
        body,
        state: "open",
        closedAt: null,
      };
      next += 1;
      return Promise.resolve(issue);
    },
    edit: (number) => {
      throw new Error(
        `file-buckets never edits an existing issue (#${number})`,
      );
    },
    reopen: (number) => {
      throw new Error(`file-buckets never reopens an issue (#${number})`);
    },
  };
};

const main = async (): Promise<void> => {
  const args = process.argv.slice(2);
  const value = (name: string): string | undefined => {
    const index = args.indexOf(name);
    return index < 0 ? undefined : args[index + 1];
  };
  const file = args.find(
    (arg, index) => !arg.startsWith("--") && !args[index - 1]?.startsWith("--"),
  );
  if (file === undefined)
    throw new Error(
      "Usage: bun scripts/fuzz-file-buckets.ts findings.jsonl [--max 5] [--confirm 2] [--apply]",
    );
  const apply = args.includes("--apply");
  const max = Number(value("--max") ?? DEFAULT_MAX_FILED);
  const buckets = bucketRecords(
    readTriageRecords(file),
    Number(value("--confirm") ?? "2"),
  );
  const github = githubIssueStore();
  const issues = await github.list();
  const plan = planFiling(buckets, issues, max);
  console.log(
    `${buckets.length} buckets: ${plan.file.length} to file, ${plan.tracked.length} already tracked, ${plan.unconfirmed.length} unconfirmed, ${plan.deferred.length} deferred past the cap of ${max}.`,
  );
  for (const { bucket, issue } of plan.tracked)
    console.log(`  tracked: ${bucket.signature} → #${issue}`);
  const context: Context = {
    runUrl: null,
    sha: plan.file[0]?.smallest.commit ?? null,
    source: "local fuzz triage",
    date: new Date().toISOString(),
    lane: "local-triage",
    trigger: RUN_TRIGGER.manual,
  };
  const store: IssueStore = apply
    ? {
        list: () => Promise.resolve(issues),
        create: github.create,
        edit: (number) => {
          throw new Error(
            `file-buckets never edits an existing issue (#${number})`,
          );
        },
        reopen: (number) => {
          throw new Error(`file-buckets never reopens an issue (#${number})`);
        },
      }
    : dryRunStore(issues);
  const filed = await fileBuckets(plan, store, context);
  console.log(
    apply
      ? `Filed ${filed.join(", ") || "nothing"} with label ${LABEL.name}.`
      : "Dry run: nothing was filed. Pass --apply to file.",
  );
};

if (import.meta.main) await main();
