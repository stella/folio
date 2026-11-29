import { describe, expect, test } from "bun:test";

import {
  failureMarker,
  failureRecord,
} from "../test/consumer-scenarios/support/failure-fingerprints";
import { RUN_TRIGGER } from "./fuzz-failure-issues";
import { fileClasses, type Issue, type IssueStore } from "./fuzz-issue-classes";
import {
  planRootCauseConsolidation,
  renderRootCausePlan,
} from "./fuzz-root-cause-consolidation";

const context = {
  runUrl: "https://github.com/example/project/actions/runs/1",
  sha: null,
  source: "test",
  date: "2026-11-29T10:00:00Z",
  lane: "nightly-swarm-fuzz",
  trigger: RUN_TRIGGER.scheduled,
};

const finding = (name: string, message: string, seed: number) => {
  const failure = new Error(message);
  const record = failureRecord(
    failureMarker({ test: name, seed, repro: `replay ${seed}`, failure }),
    failure,
  );
  return { record, seeds: [seed], records: [record] };
};

const issuesFiledFor = async (
  findings: ReturnType<typeof finding>[][],
): Promise<Issue[]> => {
  const issues: Issue[] = [];
  const store: IssueStore = {
    list: () => Promise.resolve([...issues]),
    create: (title, body) => {
      const issue: Issue = {
        number: issues.length + 1,
        title,
        body,
        state: "open",
        closedAt: null,
      };
      issues.push(issue);
      return Promise.resolve(issue);
    },
    edit: (number, body) => {
      const issue = issues.find((item) => item.number === number);
      if (issue !== undefined) issue.body = body;
      return Promise.resolve();
    },
    reopen: () => Promise.resolve(),
  };
  // Each batch files separately, the way old symptom classes split one defect.
  for (const batch of findings)
    await fileClasses({
      findings: batch,
      context,
      store,
      known: new Map(),
      adoptLegacy: false,
    });
  return issues;
};

describe("root-cause consolidation preview", () => {
  test("lists issues that share a root cause and issues that hold several", async () => {
    const sameCause =
      "[invariant:review.settled] Resolution settles\n.kept: 1 → 2";
    // Filed apart (as symptom classes used to): two issues, one root cause.
    const issues = [
      ...(await issuesFiledFor([
        [finding("packages/core/src/a.property.test.ts::one", sameCause, 1)],
      ])),
      ...(
        await issuesFiledFor([
          [finding("packages/core/src/a.property.test.ts::two", sameCause, 2)],
        ])
      ).map((issue) => Object.assign(issue, { number: 2 })),
    ];
    // A third, hand-written issue holds two root causes under one legacy key.
    const held = (
      await issuesFiledFor([
        [
          finding(
            "packages/core/src/b.property.test.ts::x",
            "[invariant:x.one] One\n.a: 1 → 2",
            3,
          ),
        ],
      ])
    )[0];
    const two = (
      await issuesFiledFor([
        [
          finding(
            "packages/core/src/b.property.test.ts::x",
            "[invariant:x.two] Two\n.b: 1 → 2",
            4,
          ),
        ],
      ])
    )[0];
    if (held === undefined || two === undefined)
      throw new Error("Missing issues");
    const rowsOf = (body: string | null) =>
      JSON.parse(
        /<!-- fuzz-class-state (\{[^\n]*\}) -->/u.exec(body ?? "")?.[1] ?? "{}",
      ) as {
        seeds: unknown[];
      };
    const merged = rowsOf(held.body);
    merged.seeds.push(...rowsOf(two.body).seeds);
    const combined: Issue = {
      ...held,
      number: 10,
      body: (held.body ?? "").replace(
        /<!-- fuzz-class-state (\{[^\n]*\}) -->/u,
        `<!-- fuzz-class-state ${JSON.stringify(merged).replaceAll("<", "\\u003c").replaceAll(">", "\\u003e")} -->`,
      ),
    };
    const human: Issue = {
      number: 11,
      title: "Something a person wrote",
      body: "No machine state here.",
      state: "open",
      closedAt: null,
    };
    const closed: Issue = {
      ...human,
      number: 12,
      state: "closed",
      closedAt: "2026-11-01",
      disposition: { type: "fixed" },
    };
    const plan = planRootCauseConsolidation([
      ...issues,
      combined,
      human,
      closed,
    ]);
    expect(plan.open).toBe(4);
    expect(plan.unparsed.map(({ number }) => number)).toEqual([11]);
    expect(plan.merges).toHaveLength(1);
    expect(plan.merges[0]).toMatchObject({ keep: 1, merge: [2] });
    expect(plan.splits.map(({ issue }) => issue)).toEqual([10]);
    const text = renderRootCausePlan(plan, "2026-11-29T10:00:00Z");
    expect(text).toContain("Preview only: no issue was edited");
    expect(text).toContain("keep #1, merge #2");
    expect(text).toContain("- #10: 2 root causes");
    expect(text).toContain("#11");
  });
});
