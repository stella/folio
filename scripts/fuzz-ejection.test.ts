import { describe, expect, setDefaultTimeout, test } from "bun:test";
import {
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { hash32 } from "../test/commit-seed";
import {
  failureMarker,
  failureRecord,
} from "../test/consumer-scenarios/support/failure-fingerprints";
import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";
import {
  consumerReplaySettings,
  consumerSeed,
  fileMainFindings,
  judge,
  packageOf,
  propertyReplays,
  readReplayAttempts,
  type ReplayAttempt,
  replayOutcome,
} from "./fuzz-ejection";
import {
  type Context,
  RUN_TRIGGER,
  type SignatureIssueStore,
  signatureOf,
} from "./fuzz-failure-issues";
import type { Issue } from "./fuzz-issue-classes";

setDefaultTimeout(subprocessTestTimeout());

const property = (fields: Record<string, unknown>): string =>
  `2026-09-29T10:00:00Z PROPERTY_FAILURE ${JSON.stringify({
    file: "packages/core/src/ai-edits/batchOverlap.test.ts",
    test: "refuses each conflict and applies the rest as one at a time would",
    seed: -440111207,
    path: "136:9:8:8",
    numRunsFactor: 1,
    ...fields,
  })}`;

describe("merge group fuzz replay", () => {
  test("the base replays the consumer flows under the seed the group's run derived", () => {
    const sha = "0302a42f5661aaaaaaaaaaaaaaaaaaaaaaaaaaaa";
    // scripts/consumer-scenarios.ts: commitSeed("consumer-scenarios fuzz") >>> 1.
    expect(consumerSeed(sha)).toBe(
      hash32(`${sha}\0consumer-scenarios fuzz`) >>> 1,
    );
    expect(consumerSeed(sha)).toBeGreaterThanOrEqual(0);
    expect(consumerReplaySettings(sha)).toEqual({
      args: ["scripts/consumer-scenarios.ts", "--typecheck"],
      env: {
        FOLIO_SCENARIO_SEED: String(consumerSeed(sha)),
        FOLIO_SCENARIO_FUZZ_RUNS: "0",
        FOLIO_SCENARIO_COLLISION_RUNS: "0",
      },
    });
  });

  test("property replays come from the failure lines, and only well-formed ones", () => {
    const log = [
      property({}),
      property({ path: "" }),
      property({ file: "../../etc/passwd.test.ts" }),
      property({ file: "packages/core/src/x.ts" }),
      property({ seed: "1; rm -rf /" }),
      property({ path: "1:2; echo" }),
      "PROPERTY_FAILURE {not json",
    ].join("\n");
    expect(propertyReplays(log)).toEqual([
      {
        file: "packages/core/src/ai-edits/batchOverlap.test.ts",
        title:
          "refuses each conflict and applies the rest as one at a time would",
        seed: -440111207,
        path: "136:9:8:8",
        factor: 1,
      },
      {
        file: "packages/core/src/ai-edits/batchOverlap.test.ts",
        title:
          "refuses each conflict and applies the rest as one at a time would",
        seed: -440111207,
        path: null,
        factor: 1,
      },
    ]);
    expect(
      packageOf("packages/core/src/ai-edits/batchOverlap.test.ts"),
    ).toEqual({
      dir: "packages/core",
      file: "src/ai-edits/batchOverlap.test.ts",
    });
    expect(packageOf("scripts/x.test.ts")).toEqual({
      dir: ".",
      file: "scripts/x.test.ts",
    });
  });

  test("a group is pre-existing only when the base fails every way the group did", () => {
    const group = [
      { fingerprint: "aaaaaaaaaaaaaaaa", test: "consumer flow a / direct" },
      { fingerprint: "bbbbbbbbbbbbbbbb", test: "consumer flow b / direct" },
    ];
    expect(
      judge(group, new Set(["aaaaaaaaaaaaaaaa", "bbbbbbbbbbbbbbbb"])),
    ).toMatchObject({
      verdict: "pre-existing",
      requeue: true,
    });
    expect(judge(group, new Set(["aaaaaaaaaaaaaaaa"]))).toMatchObject({
      verdict: "mixed",
      requeue: false,
    });
    expect(judge(group, new Set())).toMatchObject({
      verdict: "introduced",
      requeue: false,
    });
    expect(judge([], new Set(["aaaaaaaaaaaaaaaa"]))).toMatchObject({
      verdict: "none",
      requeue: false,
    });
  });
});

const mainSha = "1111111111111111111111111111111111111111";
const groupSha = "2222222222222222222222222222222222222222";
const context = {
  runUrl: "https://github.com/stella/folio/actions/runs/42",
  sha: mainSha,
  source: "merge group reproduced on main",
  date: "2026-10-02",
  lane: "merge-queue-replay",
  trigger: RUN_TRIGGER.mergeGroup,
} satisfies Context;
const finding = (fixture: string) => {
  const error = new Error("step 3: no comment");
  const marker = failureMarker({
    test: `consumer flow ${fixture} / direct`,
    seed: 1026398907,
    path: null,
    repro: "FOLIO_SCENARIO_SEED=1026398907 bun scripts/consumer-scenarios.ts",
    failure: error,
  });
  const record = failureRecord(marker, error);
  return { record, seeds: [marker.seed], records: [record] };
};
const signatureIdOf = (fixture: string): string =>
  signatureOf(finding(fixture).record.marker).id;
const withStore = async (
  body: (fixture: {
    root: string;
    store: SignatureIssueStore;
    writes: Issue[];
    reads: () => number;
  }) => Promise<void>,
) => {
  const root = mkdtempSync(path.join(tmpdir(), "folio-main-replay-"));
  mkdirSync(path.join(root, "test"));
  writeFileSync(
    path.join(root, "test/known-failure-fingerprints.json"),
    JSON.stringify({ known: [] }),
  );
  const writes: Issue[] = [];
  let reads = 0;
  const store = {
    list: async () => {
      reads++;
      return writes;
    },
    create: async (title: string, issueBody: string) => {
      const issue = {
        number: writes.length + 1,
        title,
        body: issueBody,
        createdAt: "2026-10-01T00:00:00Z",
        state: "open",
        closedAt: null,
      } satisfies Issue;
      writes.push(issue);
      return issue;
    },
    edit: async () => {
      throw new Error("Unexpected issue edit");
    },
    reopen: async () => {
      throw new Error("Unexpected issue reopen");
    },
    close: async () => {
      throw new Error("Unexpected issue close");
    },
  } satisfies SignatureIssueStore;
  try {
    await body({ root, store, writes, reads: () => reads });
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
};

test("group-only failures file nothing through the issue store", async () => {
  await withStore(async ({ store, writes, reads }) => {
    const group = finding("stories");
    const judged = await fileMainFindings({
      findings: [group],
      attempts: [
        {
          requested: [group.record.marker.fingerprint],
          outcome: { status: "passed", fingerprints: [] },
        },
      ],
      context,
      store,
    });
    expect(judged.verdict).toBe("introduced");
    expect(judged.fingerprints.at(0)?.issue).toBeNull();
    expect(writes).toHaveLength(0);
    expect(reads()).toBe(0);
  });
});

test("matching main failures file one issue per reproduced fingerprint", async () => {
  await withStore(async ({ store, writes }) => {
    const findings = [
      finding("stories"),
      finding("comments"),
      finding("lists"),
    ];
    const confirmed = findings
      .slice(0, 2)
      .map(({ record }) => record.marker.fingerprint);
    const judged = await fileMainFindings({
      findings,
      attempts: [
        {
          requested: findings.map(({ record }) => record.marker.fingerprint),
          outcome: { status: "failed", fingerprints: confirmed },
        },
      ],
      context,
      store,
    });
    expect(judged.verdict).toBe("mixed");
    expect(writes).toHaveLength(2);
    for (const [index, fixture] of ["stories", "comments"].entries())
      expect(writes.at(index)?.body).toContain(signatureIdOf(fixture));
    for (const issue of writes)
      expect(issue.body).not.toContain(signatureIdOf("lists"));
    expect(judged.fingerprints.map(({ issue }) => issue)).toEqual([
      "#1",
      "#2",
      null,
    ]);
  });
});

test("a failing base replay reproduces only requested fingerprints present in its log", async () => {
  await withStore(async ({ store, writes }) => {
    const findings = [finding("stories"), finding("comments")];
    const fingerprints = findings.map(
      ({ record }) => record.marker.fingerprint,
    );
    const matching = findings[0]!.record.marker;
    const unrelatedMarker = finding("lists").record.marker;
    const outcome = replayOutcome({
      output: [
        `FOLIO_FAILURE ${JSON.stringify(unrelatedMarker)}`,
        `FOLIO_FAILURE ${JSON.stringify(matching)}`,
        "1 pass",
        "1 fail",
      ].join("\n"),
      exitCode: 1,
    });
    const judged = await fileMainFindings({
      findings,
      attempts: [
        {
          requested: fingerprints,
          outcome,
        },
      ],
      context,
      store,
    });
    expect(
      judged.fingerprints.map(({ reproducedOnBase }) => reproducedOnBase),
    ).toEqual([true, false]);
    expect(writes).toHaveLength(1);
    expect(writes[0]?.body).toContain(signatureIdOf("stories"));
    expect(writes[0]?.body).not.toContain(signatureIdOf("comments"));
    expect(writes[0]?.body).not.toContain(signatureIdOf("lists"));
  });
});

test("a fingerprint counts only in the replay that requested it", async () => {
  await withStore(async ({ store, writes }) => {
    const findings = [finding("stories"), finding("comments")];
    const [stories, comments] = findings.map(
      ({ record }) => record.marker.fingerprint,
    );
    if (stories === undefined || comments === undefined)
      throw new Error("Missing fixture fingerprints");
    const judged = await fileMainFindings({
      findings,
      attempts: [
        // The consumer replay fails and also logs the comments fingerprint,
        // which only the separate passing replay below asked about.
        {
          requested: [stories],
          outcome: { status: "failed", fingerprints: [stories, comments] },
        },
        {
          requested: [comments],
          outcome: { status: "passed", fingerprints: [] },
        },
      ],
      context,
      store,
    });
    expect(
      judged.fingerprints.map(({ reproducedOnBase }) => reproducedOnBase),
    ).toEqual([true, false]);
    expect(writes).toHaveLength(1);
    expect(writes[0]?.body).toContain(signatureIdOf("stories"));
    expect(writes[0]?.body).not.toContain(signatureIdOf("comments"));
  });
});

test("unavailable or incomplete main replay prevents every store access", async () => {
  await withStore(async ({ store, writes, reads }) => {
    const findings = [finding("stories"), finding("comments")];
    const fingerprint = findings.at(0)?.record.marker.fingerprint;
    if (fingerprint === undefined)
      throw new Error("Missing fixture fingerprint");
    const valid = {
      requested: [fingerprint],
      outcome: { status: "failed", fingerprints: [fingerprint] },
    } satisfies ReplayAttempt;
    const cases: ReplayAttempt[][] = [
      [],
      [valid],
      [
        valid,
        {
          requested: [],
          outcome: {
            status: "unavailable",
            message: "Main replay could not run",
          },
        },
      ],
      [
        {
          requested: findings.map(({ record }) => record.marker.fingerprint),
          outcome: { status: "failed", fingerprints: [] },
        },
      ],
    ];
    for (const attempts of cases) {
      await expect(
        fileMainFindings({ findings, attempts, context, store }),
      ).rejects.toThrow();
      expect(writes).toHaveLength(0);
      expect(reads()).toBe(0);
    }
  });
});

test("replay execution distinguishes actual tests from setup, no-match, timeout and unrelated failure", () => {
  const marker = finding("stories").record.marker;
  const failure = `FOLIO_FAILURE ${JSON.stringify(marker)}\nℹ pass 0\nℹ fail 1`;
  expect(replayOutcome({ output: failure, exitCode: 1 })).toEqual({
    status: "failed",
    fingerprints: [marker.fingerprint],
  });
  for (const output of ["1 pass\n0 fail", "ℹ pass 1\nℹ fail 0"]) {
    expect(replayOutcome({ output, exitCode: 0 })).toEqual({
      status: "passed",
      fingerprints: [],
    });
  }
  for (const input of [
    { output: "Module missing", exitCode: 1 },
    { output: "ℹ tests 0\nℹ pass 0\nℹ fail 0", exitCode: 0 },
    { output: "1 fail", exitCode: 1 },
    { output: failure, exitCode: null, error: "Replay timed out" },
    { output: failure, exitCode: 0 },
  ])
    expect(replayOutcome(input).status).toBe("unavailable");
});

test("report evidence requires a completed replay tied to the pinned main and group", async () => {
  await withStore(async ({ root }) => {
    const options = { baseLogs: root, groupSha, baseSha: mainSha };
    expect(() => readReplayAttempts(options)).toThrow("did not complete");
    const attempts = [
      {
        requested: [finding("stories").record.marker.fingerprint],
        outcome: { status: "passed", fingerprints: [] },
      },
    ];
    writeFileSync(
      path.join(root, "replay-complete.json"),
      JSON.stringify({ group: groupSha, main: mainSha, attempts }),
    );
    expect(readReplayAttempts(options)).toEqual(attempts);
    expect(() => readReplayAttempts({ ...options, baseSha: groupSha })).toThrow(
      "does not match",
    );
    const cli = expectExited(
      runChild(
        [
          "bun",
          "scripts/fuzz-ejection.ts",
          "report",
          "--queue-logs",
          root,
          "--base-logs",
          path.join(root, "missing"),
          "--group-sha",
          groupSha,
          "--base-sha",
          mainSha,
          "--dry-run",
        ],
        { cwd: path.resolve(import.meta.dir, "..") },
      ),
    );
    expect(cli.exitCode).not.toBe(0);
    expect(cli.stderr).toContain("Main replay did not complete");
  });
});

test("ejection workflow pins main and separates replay from issue writes", () => {
  const workflow = Bun.YAML.parse(
    readFileSync(
      path.resolve(
        import.meta.dir,
        "../.github/workflows/fuzz-ejection-replay.yml",
      ),
      "utf8",
    ),
  );
  const { replay, report } = workflow.jobs;
  expect(replay.permissions).toEqual({ actions: "read", contents: "read" });
  expect(report.needs).toBe("replay");
  expect(report.concurrency).toEqual({
    group: "fuzz-failure-issues",
    queue: "max",
    "cancel-in-progress": false,
  });
  const pin = replay.steps.find((step: { id?: string }) => step.id === "base");
  expect(pin.run).toContain('commits/main" --jq');
  expect(pin.run).not.toContain(".parents[0]");
  const checkouts = replay.steps.filter(
    (step: { uses?: string; with?: { path?: string } }) =>
      step.uses?.startsWith("actions/checkout@") &&
      step.with?.path !== "workflow-source",
  );
  expect(checkouts).toHaveLength(2);
  for (const checkout of checkouts)
    expect(checkout.with.ref).toBe("${{ steps.base.outputs.sha }}");
  // Only the Bun setup action comes from the workflow's own commit, and only
  // the actions directory of it.
  const actions = replay.steps.find(
    (step: { with?: { path?: string } }) =>
      step.with?.path === "workflow-source",
  );
  expect(actions.with).toEqual({
    path: "workflow-source",
    "sparse-checkout": ".github/actions",
    "persist-credentials": false,
  });
  const execution = replay.steps.find((step: { run?: string }) =>
    step.run?.includes("fuzz-ejection.ts replay"),
  );
  expect(execution.run).toContain('--base-sha "${BASE_SHA}"');
  expect(execution.env.BASE_SHA).toBe("${{ steps.base.outputs.sha }}");
  expect(
    report.steps.some((step: { run?: string }) =>
      step.run?.includes("gh pr comment"),
    ),
  ).toBe(false);
});

test("merge-group exploration findings are filed without a replay", () => {
  const workflow = Bun.YAML.parse(
    readFileSync(
      path.resolve(
        import.meta.dir,
        "../.github/workflows/fuzz-ejection-replay.yml",
      ),
      "utf8",
    ),
  );
  const { replay, exploration } = workflow.jobs;
  const scan = replay.steps.find((step: { id?: string }) => step.id === "logs");
  expect(scan.run).toContain(`grep -vq '"exploration":true'`);
  expect(exploration.if).toBe(
    "github.event.workflow_run.event == 'merge_group'",
  );
  expect(exploration.needs).toBeUndefined();
  expect(exploration.permissions).toEqual({
    actions: "read",
    contents: "read",
    issues: "write",
  });
  expect(exploration.concurrency.group).toBe("fuzz-failure-issues");
  const download = exploration.steps.find((step: { uses?: string }) =>
    step.uses?.startsWith("actions/download-artifact@"),
  );
  expect(download.with.pattern).toBe("fuzz-exploration-*");
  expect(download.with["run-id"]).toBe("${{ github.event.workflow_run.id }}");
  const filing = exploration.steps.find((step: { run?: string }) =>
    step.run?.includes("fuzz-failure-issues.ts"),
  );
  expect(filing.run).toContain("--records exploration");
  expect(filing.run).toContain("--trigger merge-group");
  expect(filing.run).toContain("--result failure");
});
