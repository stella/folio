import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import { itemAt } from "../test/itemAt";
import type { Issue } from "./fuzz-issue-classes";
import {
  check,
  FILED_STEPS,
  type Get,
  githubReader,
  type IssueStoreWrites,
  MAX_RAISED,
  type Plan,
  type ScheduledWorkflow,
  scheduledWorkflows,
  stoppedAfter,
  summaryOf,
  sync,
} from "./scheduled-jobs";
import { committedWorkflows } from "./workflow-durations";

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

/** An answer of the API, recorded on 2026-12-26 and cut to the fields named in it. */
const recorded = (name: string): Record<string, unknown> => {
  const value: unknown = JSON.parse(
    readFileSync(
      path.join(import.meta.dir, "fixtures/scheduled-jobs", `${name}.json`),
      "utf8",
    ),
  );
  return isRecord(value) ? value : panic(`${name} is not a mapping`);
};

/** A recorded run list as it stood before its newest `count` runs. */
const without = (name: string, count: number): Record<string, unknown> => {
  const answer = recorded(name);
  const runs = answer["workflow_runs"];
  return {
    ...answer,
    workflow_runs: Array.isArray(runs) ? runs.slice(count) : [],
  };
};

const PDF: ScheduledWorkflow = {
  file: "nightly-corpus-pdf.yml",
  name: "Nightly Corpus PDF",
  crons: ["13 3 * * *"],
};
const EXCEPTIONS: ScheduledWorkflow = {
  file: "expiring-exceptions.yml",
  name: "Expiring exceptions",
  crons: ["23 7 * * *"],
};
const FUZZ: ScheduledWorkflow = {
  file: "continuous-fuzz.yml",
  name: "Continuous Fuzz",
  crons: ["41 */2 * * *"],
};
const LONG: ScheduledWorkflow = {
  file: "nightly-long-fuzz.yml",
  name: "Nightly Long Flows",
  crons: ["29 4 * * *"],
};

const NOW = new Date("2026-12-26T19:00:00Z");
const FAILED_FUZZ_RUN = 51977076805;

type Answers = {
  runs: Readonly<Record<string, unknown>>;
  jobs?: Readonly<Record<string, unknown>>;
  fuzzIssues?: unknown[];
  state?: string;
  changedAt?: string;
};

const answering =
  ({
    runs,
    jobs = {},
    fuzzIssues = [],
    state = "active",
    changedAt,
  }: Answers): Get =>
  (endpoint) => {
    const [, file] =
      /^actions\/workflows\/([^/]+)\/runs\?event=schedule&branch=main&/u.exec(
        endpoint,
      ) ?? [];
    if (file !== undefined && Object.hasOwn(runs, file))
      return Promise.resolve(runs[file]);
    const [, run] = /^actions\/runs\/(\d+)\/jobs\?/u.exec(endpoint) ?? [];
    if (run !== undefined && Object.hasOwn(jobs, run))
      return Promise.resolve(jobs[run]);
    if (endpoint.startsWith("actions/workflows?"))
      return Promise.resolve({
        workflows: Object.keys(runs).map((name) => ({
          path: `.github/workflows/${name}`,
          state,
        })),
      });
    if (endpoint.startsWith("issues?state=all&labels=fuzz-failure&"))
      return Promise.resolve(fuzzIssues);
    if (endpoint.startsWith("commits?") && changedAt !== undefined)
      return Promise.resolve([{ commit: { committer: { date: changedAt } } }]);
    return Promise.reject(new Error(`HTTP 502 ${endpoint}`));
  };

/** The issue tracker in memory, with a log of the writes. */
const tracker = (start: readonly Issue[] = []) => {
  const issues = new Map(start.map((issue) => [issue.number, issue]));
  const writes: string[] = [];
  const at = (number: number): Issue =>
    issues.get(number) ?? panic(`No issue ${number}`);
  const store: IssueStoreWrites = {
    create: (title, body) => {
      const number = 100 + issues.size;
      const issue: Issue = {
        number,
        title,
        body,
        createdAt: NOW.toISOString(),
        state: "open",
        closedAt: null,
      };
      issues.set(number, issue);
      writes.push(`create ${number}`);
      return Promise.resolve(issue);
    },
    edit: (number, content) => {
      issues.set(number, { ...at(number), ...content });
      writes.push(`edit ${number}`);
      return Promise.resolve();
    },
    reopen: (number) => {
      const { title, body, createdAt } = at(number);
      issues.set(number, {
        number,
        title,
        body,
        createdAt,
        state: "open",
        closedAt: null,
      });
      writes.push(`reopen ${number}`);
      return Promise.resolve();
    },
    close: (number, reason) => {
      const { title, body, createdAt } = at(number);
      issues.set(number, {
        number,
        title,
        body,
        createdAt,
        state: "closed",
        closedAt: NOW.toISOString(),
        disposition: { type: "fixed" },
      });
      writes.push(`close ${number} ${reason}`);
      return Promise.resolve();
    },
  };
  return {
    store,
    writes,
    issues: () => Promise.resolve([...issues.values()]),
    only: (): Issue => {
      expect(issues.size).toBe(1);
      return itemAt([...issues.values()], 0);
    },
  };
};
type Tracker = ReturnType<typeof tracker>;

type RunOptions = {
  workflows: readonly ScheduledWorkflow[];
  get: Get;
  on: Tracker;
  now?: Date;
};
const run = ({ workflows, get, on, now = NOW }: RunOptions): Promise<Plan> =>
  sync({
    workflows,
    read: githubReader(get),
    issues: on.issues,
    store: on.store,
    now,
  });

const pdfFails = answering({
  runs: { [PDF.file]: recorded("runs-nightly-corpus-pdf") },
  jobs: { 51889222777: recorded("jobs-51889222777") },
});

describe("the issue of a scheduled workflow", () => {
  test("opens on a failure, names run, jobs and steps, and stays as it is without news", async () => {
    const on = tracker();
    await run({ workflows: [PDF], get: pdfFails, on });
    expect(on.only()).toMatchObject({
      title: "Scheduled job fails: Nightly Corpus PDF",
      state: "open",
    });
    expect(on.only().body).toBe(
      [
        "<!-- scheduled-job: nightly-corpus-pdf.yml state=failing run=51889222777 -->",
        "Workflow: `Nightly Corpus PDF`, `.github/workflows/nightly-corpus-pdf.yml`",
        "",
        "The latest scheduled run failed: [run 51889222777](https://github.com/stella/folio/actions/runs/51889222777) of 2026-12-26.",
        "Failed in a row: 8, since [run 50436595912](https://github.com/stella/folio/actions/runs/50436595912) of 2026-12-19.",
        "",
        "Failed jobs and steps:",
        "- `Corpus PDF export audit (shard 1/4)`: `Audit the PDF export`",
        "- `Corpus PDF export audit (shard 2/4)`: `Audit the PDF export`",
        "- `Corpus PDF export audit (shard 3/4)`: `Audit the PDF export`",
        "- `Corpus PDF export audit (shard 4/4)`: `Audit the PDF export`",
        "",
        "This text is replaced at every check, and the issue closes itself once a scheduled run passes. Comments stay.",
        "",
      ].join("\n"),
    );
    await run({ workflows: [PDF], get: pdfFails, on });
    expect(on.writes).toEqual(["create 100"]);
  });

  test("is updated, closed by a pass and reopened by the next failure", async () => {
    const on = tracker();
    const failed = { 51747305777: recorded("jobs-51747305777") };
    // The list one night earlier, then two: the newest failure and one before.
    const nights = (count: number, now: string) => ({
      workflows: [EXCEPTIONS],
      get: answering({
        runs: { [EXCEPTIONS.file]: without("runs-expiring-exceptions", count) },
        jobs: { ...failed, 51535818676: recorded("jobs-51747305777") },
      }),
      on,
      now: new Date(now),
    });
    await run(nights(2, "2026-12-24T10:00:00Z"));
    await run(nights(1, "2026-12-25T10:00:00Z"));
    expect(on.only().body).toContain("run=51747305777");
    await run(nights(0, "2026-12-26T10:00:00Z"));
    expect(on.only()).toMatchObject({ state: "closed" });
    expect(on.only().body).toContain("Passes again: [run 51915325585]");
    await run(nights(0, "2026-12-26T11:00:00Z"));
    expect(on.writes).toEqual([
      "create 100",
      "edit 100",
      "edit 100",
      "close 100 completed",
    ]);

    // The next failure comes back to the same issue.
    const failing = recorded("runs-nightly-corpus-pdf");
    await run({
      workflows: [EXCEPTIONS],
      get: answering({
        runs: { [EXCEPTIONS.file]: failing },
        jobs: { 51889222777: recorded("jobs-51747305777") },
      }),
      on,
    });
    expect(on.only()).toMatchObject({ number: 100, state: "open" });
    expect(on.writes.slice(4)).toEqual(["edit 100", "reopen 100"]);
  });

  test("closed by hand stays closed until another run fails", async () => {
    const on = tracker();
    await run({ workflows: [PDF], get: pdfFails, on });
    await on.store.close(100, "completed");
    await run({ workflows: [PDF], get: pdfFails, on });
    expect(on.only()).toMatchObject({ state: "closed" });
  });

  test("closes when its workflow has no schedule any more", async () => {
    const on = tracker();
    await run({ workflows: [PDF], get: pdfFails, on });
    await run({ workflows: [], get: pdfFails, on });
    expect(on.only()).toMatchObject({ state: "closed" });
  });
});

describe("a run red over findings", () => {
  const onlyFindings = {
    jobs: [
      {
        name: "File failures by signature",
        conclusion: "failure",
        steps: [
          {
            name: "Open or update one issue per root cause",
            conclusion: "success",
          },
          {
            name: "Fail on findings no open issue tracked",
            conclusion: "failure",
          },
        ],
      },
      { name: "Consumer-scenario fuzz", conclusion: "success", steps: [] },
    ],
  };
  const filed = (id: number) => ({
    number: 7,
    title: "Fuzz checks",
    state: "closed",
    state_reason: "completed",
    created_at: "2026-12-26T17:16:34Z",
    closed_at: "2026-12-26T17:26:10Z",
    body: `Runs: https://github.com/stella/folio/actions/runs/${id}`,
  });
  const fuzz = (jobs: unknown, fuzzIssues: unknown[]) =>
    answering({
      runs: { [FUZZ.file]: recorded("runs-continuous-fuzz") },
      jobs: { [FAILED_FUZZ_RUN]: jobs },
      fuzzIssues,
    });

  test("opens nothing when an issue names the run, and closes what was open", async () => {
    const on = tracker();
    // The recorded run: the reporter itself failed, so nothing was filed.
    await run({
      workflows: [FUZZ],
      get: fuzz(recorded(`jobs-${FAILED_FUZZ_RUN}`), []),
      on,
    });
    expect(on.only().body).toContain(
      "- `File failures by signature`: `Open or update one issue per root cause`",
    );
    await run({
      workflows: [FUZZ],
      get: fuzz(onlyFindings, [filed(FAILED_FUZZ_RUN)]),
      on,
    });
    expect(on.only()).toMatchObject({ state: "closed" });
    expect(on.only().body).toContain("have their own issues");
    const fresh = tracker();
    await run({
      workflows: [FUZZ],
      get: fuzz(onlyFindings, [filed(FAILED_FUZZ_RUN)]),
      on: fresh,
    });
    expect(fresh.writes).toEqual([]);
  });

  test.each([
    ["no issue names it", onlyFindings, []],
    [
      "an issue names only a longer run id",
      onlyFindings,
      [filed(Number(`${FAILED_FUZZ_RUN}1`))],
    ],
    [
      "its reporter failed after filing",
      recorded(`jobs-${FAILED_FUZZ_RUN}`),
      [filed(FAILED_FUZZ_RUN)],
    ],
    [
      "another job ran out of time",
      {
        jobs: [
          ...onlyFindings.jobs,
          { name: "Property fuzz (1/10)", conclusion: "cancelled", steps: [] },
        ],
      },
      [filed(FAILED_FUZZ_RUN)],
    ],
    [
      "another job failed in its setup",
      {
        jobs: [
          ...onlyFindings.jobs,
          {
            name: "Property fuzz (1/10)",
            conclusion: "failure",
            steps: [{ name: "Run bun install", conclusion: "failure" }],
          },
        ],
      },
      [filed(FAILED_FUZZ_RUN)],
    ],
  ])("still opens one when %s", async (_name, jobs, fuzzIssues) => {
    const on = tracker();
    await run({ workflows: [FUZZ], get: fuzz(jobs, fuzzIssues), on });
    expect(on.writes).toEqual(["create 100"]);
  });
});

describe("a workflow without a verdict", () => {
  const cancelled = (days: readonly string[]) =>
    days.map((at, index) => ({
      id: 60_000_000_000 - index,
      html_url: `https://github.com/stella/folio/actions/runs/${60_000_000_000 - index}`,
      conclusion: "cancelled",
      created_at: at,
    }));
  const after = (days: readonly string[]) => {
    const answer = recorded("runs-expiring-exceptions");
    const runs = answer["workflow_runs"];
    return {
      workflow_runs: [...cancelled(days), ...(Array.isArray(runs) ? runs : [])],
    };
  };
  const exceptions = (runs: unknown, state?: string) =>
    answering({
      runs: { [EXCEPTIONS.file]: runs },
      ...(state === undefined ? {} : { state }),
    });

  test("a cancelled run is neither red nor green", async () => {
    // As recorded on 2026-11-22: that night's run met its time limit.
    const green = tracker();
    const long = without("runs-nightly-long-fuzz", 34);
    expect(long).toMatchObject({
      workflow_runs: expect.arrayContaining([
        expect.objectContaining({ id: 44985649665, conclusion: "cancelled" }),
      ]),
    });
    await run({
      workflows: [LONG],
      get: answering({ runs: { [LONG.file]: long } }),
      on: green,
      now: new Date("2026-11-22T10:47:00Z"),
    });
    expect(green.writes).toEqual([]);

    const red = tracker();
    const failing = recorded("runs-nightly-corpus-pdf")["workflow_runs"];
    await run({
      workflows: [PDF],
      get: answering({
        runs: {
          [PDF.file]: {
            workflow_runs: [
              ...cancelled(["2026-12-27T03:15:00Z"]),
              ...(Array.isArray(failing) ? failing : []),
            ],
          },
        },
        jobs: { 51889222777: recorded("jobs-51889222777") },
      }),
      on: red,
      now: new Date("2026-12-27T10:47:00Z"),
    });
    expect(red.only().body).toContain("Failed in a row: 8, since");
  });

  test("one whose runs were all cancelled through two starts has stopped", async () => {
    const on = tracker();
    const options = {
      workflows: [EXCEPTIONS],
      get: exceptions(after(["2026-12-28T07:25:00Z", "2026-12-27T07:25:00Z"])),
      on,
    };
    await run({ ...options, now: new Date("2026-12-28T13:22:00Z") });
    expect(on.writes).toEqual([]);
    await run({ ...options, now: new Date("2026-12-28T13:24:00Z") });
    expect(on.only().title).toBe(
      "Scheduled job no longer runs: Expiring exceptions",
    );
    expect(on.only().body).toContain(
      "No scheduled run has finished since [run 51915325585]",
    );
    expect(on.only().body).toContain(
      "Runs cancelled or stopped at their time limit since: 2,",
    );
  });

  test("one GitHub disabled has stopped, and its return closes the issue", async () => {
    const on = tracker();
    const runs = recorded("runs-expiring-exceptions");
    await run({
      workflows: [EXCEPTIONS],
      get: exceptions(runs, "disabled_inactivity"),
      on,
      now: new Date("2027-01-10T10:47:00Z"),
    });
    expect(on.only().body).toContain("No run was started.");
    expect(on.only().body).toContain("`disabled_inactivity`");
    await run({ workflows: [EXCEPTIONS], get: exceptions(runs), on });
    expect(on.only()).toMatchObject({ state: "closed" });
  });

  test("a new schedule is left alone until its second start is overdue", async () => {
    const on = tracker();
    const options = {
      workflows: [PDF],
      get: answering({
        runs: { [PDF.file]: { workflow_runs: [] } },
        changedAt: "2026-12-26T12:00:00Z",
      }),
      on,
    };
    await run({ ...options, now: new Date("2026-12-28T09:12:00Z") });
    expect(on.writes).toEqual([]);
    await run({ ...options, now: new Date("2026-12-28T09:14:00Z") });
    expect(on.only().body).toContain("No scheduled run has finished yet");
  });

  test("the limit follows the schedule", () => {
    const from = new Date("2026-12-26T00:00:00Z");
    expect(stoppedAfter(["41 */2 * * *"], from)).toEqual(
      new Date("2026-12-26T08:41:00Z"),
    );
    expect(stoppedAfter(["0 6 * * 1"], from)).toEqual(
      new Date("2027-01-04T12:00:00Z"),
    );
  });
});

describe("the sync", () => {
  test("changes nothing when any read fails", async () => {
    const on = tracker();
    await run({ workflows: [PDF], get: pdfFails, on });
    const before = [...on.writes];
    // The first workflow has news; the second one's jobs cannot be read.
    const get = answering({
      runs: {
        [EXCEPTIONS.file]: recorded("runs-expiring-exceptions"),
        [PDF.file]: without("runs-nightly-corpus-pdf", 1),
      },
    });
    await expect(
      run({ workflows: [EXCEPTIONS, PDF], get, on }),
    ).rejects.toThrow("HTTP 502");
    await expect(
      run({
        workflows: [PDF],
        get: answering({
          runs: { [PDF.file]: { message: "Not what we asked" } },
        }),
        on,
      }),
    ).rejects.toThrow("Invalid GitHub response");
    expect(on.writes).toEqual(before);
  });

  test("raises a limited number of issues and names the rest", async () => {
    const workflows = Array.from({ length: MAX_RAISED + 2 }, (_, index) => ({
      ...PDF,
      file: `job-${index}.yml`,
      name: `Job ${index}`,
    }));
    const get = answering({
      runs: Object.fromEntries(
        workflows.map(({ file }) => [
          file,
          recorded("runs-nightly-corpus-pdf"),
        ]),
      ),
      jobs: { 51889222777: recorded("jobs-51889222777") },
    });
    const on = tracker();
    const planned = await run({ workflows, get, on });
    expect(on.writes).toHaveLength(MAX_RAISED);
    expect(summaryOf(planned)).toContain(
      "over the limit, waits: Scheduled job fails: Job 6",
    );
    await run({ workflows, get, on });
    expect(on.writes).toHaveLength(MAX_RAISED + 2);
  });

  test("writes names as inert text", async () => {
    const planned = await check({
      workflows: [PDF],
      read: githubReader(
        answering({
          runs: { [PDF.file]: recorded("runs-nightly-corpus-pdf") },
          jobs: {
            51889222777: {
              jobs: [
                {
                  name: "a `b`\n<!-- scheduled-job: x state=y run=1 --> @c",
                  conclusion: "failure",
                  steps: [],
                },
              ],
            },
          },
        }),
      ),
      issues: () => Promise.resolve([]),
      now: NOW,
    });
    expect(planned.actions.at(0)?.content.body).toContain(
      "- `a b <!-- scheduled-job: x state=y run=1 --> @c`: `failure`, no failed step",
    );
  });
});

describe("the committed workflows", () => {
  const committed = committedWorkflows();

  test("every schedule is read, this one too", () => {
    const found = scheduledWorkflows(committed);
    const sources = [
      ...new Bun.Glob("*.yml").scanSync(
        path.join(import.meta.dir, "../.github/workflows"),
      ),
    ].filter((file) =>
      /^\s+- cron:/mu.test(
        readFileSync(
          path.join(import.meta.dir, "../.github/workflows", file),
          "utf8",
        ),
      ),
    );
    expect(found.map(({ file }) => file).toSorted()).toEqual(
      sources.toSorted(),
    );
    expect(sources).toContain("scheduled-job-issues.yml");
    for (const { crons } of found) stoppedAfter(crons, NOW);
  });

  test("a step that counts as filed exists under its name", () => {
    const steps = new Set(
      [...committed.values()].flatMap((workflow) => {
        const jobs = isRecord(workflow) ? workflow["jobs"] : undefined;
        return Object.values(isRecord(jobs) ? jobs : {}).flatMap((job) => {
          const listed = isRecord(job) ? job["steps"] : undefined;
          return (Array.isArray(listed) ? listed : []).flatMap(
            (step: unknown) => (isRecord(step) ? [step["name"]] : []),
          );
        });
      }),
    );
    for (const step of FILED_STEPS) expect(steps).toContain(step);
  });
});
