import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import {
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  failureMarker,
  failureRecord,
  shellQuote,
} from "../test/consumer-scenarios/support/failure-fingerprints";
import { assertProperty, propertyTestTimeout } from "../test/property-testing";
import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";
import {
  CONSUMER_SCENARIO_REPLAY_INPUTS,
  consumerScenarioInputs,
  parseConsumerArgs,
} from "./consumer-scenario-args";
import { extractFailureMarkers } from "./failure-fingerprints";
import {
  artifactInputs,
  AUTO_CLOSE_CLEAN_RUNS,
  brokenRunFindings,
  cliRepro,
  type CloseReason,
  collectFindings,
  type Context,
  fileFindings,
  type Finding,
  type IssueContent,
  LABEL,
  MAX_LISTED_SEEDS,
  parseClosingCommitPages,
  parseCommentPages,
  parseFailureRecord,
  parseIssuePages,
  parseIssueResponse,
  parseSignatureState,
  plainFailureFindings,
  plainFailures,
  readFindings,
  renderSignatureIssue,
  requireFindings,
  resolved,
  RUN_TRIGGER,
  shellWords,
  type SignatureIssueStore,
  signatureOf,
  type SignatureState,
  TITLE_FORMAT,
  TITLE_PREFIX,
} from "./fuzz-failure-issues";
import {
  fileClasses,
  type Issue,
  type IssueStore,
  QUIET_LABEL,
} from "./fuzz-issue-classes";

setDefaultTimeout(subprocessTestTimeout(2));

const marker = (seed: number, message = "step 3: no comment") =>
  failureMarker({
    test: "consumer flow comments / suggested",
    seed,
    repro: `FOLIO_SCENARIO_SEED=${seed} bun scripts/consumer-scenarios.ts --only '^fuzz run 0 \\('`,
    failure: new Error(message),
  });

describe("fuzz failure issues", () => {
  test("one finding per fingerprint; a record beats a bare marker and a shorter flow wins", () => {
    const long = failureRecord(marker(1), new Error("step 3: no comment"), {
      flow: { steps: [1, 2, 3] },
      shrink: { steps: 3, from: 10, attempts: 40 },
    });
    const short = failureRecord(marker(2), new Error("step 1: no comment"), {
      flow: { steps: [1] },
      shrink: { steps: 1, from: 12, attempts: 55 },
    });
    const other = marker(3, "block texts differ");
    const findings = collectFindings(
      [long, short],
      [marker(1), marker(4), other],
    );
    expect(findings).toHaveLength(2);
    expect(findings[0]?.record).toBe(short);
    expect(findings[0]?.seeds).toEqual([1, 2, 4]);
    expect(findings[0]?.records?.map(({ marker: item }) => item.repro)).toEqual(
      [marker(1).repro, marker(2).repro, marker(4).repro],
    );
    expect(findings[1]?.record.marker.fingerprint).toBe(other.fingerprint);
    expect(findings[1]?.record.replays).toEqual([other.repro]);
  });

  test("shrunk and unshrunk fingerprints retain separate issue identities", () => {
    const failure = new Error("step 3: no comment");
    const shrunk = failureRecord(
      failureMarker({
        test: "consumer flow comments / suggested",
        seed: 1,
        repro: "replay",
        failure,
        flow: "commentOnBlock > accept all",
      }),
      failure,
    );
    const findings = collectFindings([shrunk], [marker(5)]);
    expect(findings).toHaveLength(2);
    expect(findings[0]?.seeds).toEqual([1]);
    expect(findings[0]?.record.marker.primary).toBe(marker(5).fingerprint);
    expect(findings[0]?.records?.map(({ marker: item }) => item.seed)).toEqual([
      1,
    ]);
    expect(findings[1]?.seeds).toEqual([5]);
  });

  test("a shorter record also wins for the same seed's replay row", () => {
    const failure = new Error("step 3: no comment");
    const long = failureRecord(marker(1), failure, {
      replays: ["long replay"],
      shrink: { steps: 3, from: 10, attempts: 5 },
    });
    const short = failureRecord(marker(1), failure, {
      replays: ["short replay"],
      shrink: { steps: 1, from: 10, attempts: 6 },
    });
    const [finding] = collectFindings([long, short], [marker(1)]);
    expect(finding?.records).toEqual([short]);
  });

  test("records are validated before they reach an issue", () => {
    const record = failureRecord(marker(1), new Error("step 3: no comment"));
    expect(parseFailureRecord(JSON.parse(JSON.stringify(record)))).toEqual(
      record,
    );
    expect(
      parseFailureRecord({ ...record, replays: ["one\nline"] }),
    ).toBeNull();
    expect(parseFailureRecord({ ...record, replays: [] })).toBeNull();
    expect(
      parseFailureRecord({ ...record, marker: { fingerprint: 1 } }),
    ).toBeNull();
    expect(parseFailureRecord({ ...record, version: 2 })).toBeNull();
  });
});

test("GitHub REST and CLI issue identities validate before filing", () => {
  const fields = {
    number: 20,
    title: "List numbering: listLevel mismatch",
    body: null,
    createdAt: "2026-09-30T00:00:00Z",
  };
  expect(
    parseIssueResponse({ ...fields, state: "open", closed_at: null }),
  ).toEqual({
    ...fields,
    state: "open",
    closedAt: null,
  });
  expect(
    parseIssueResponse({ ...fields, state: "CLOSED", closedAt: "2026-10-01" })
      .state,
  ).toBe("closed");
  expect(
    parseIssueResponse({
      ...fields,
      state: "closed",
      closed_at: "2026-10-01",
      state_reason: "not_planned",
    }),
  ).toEqual({
    ...fields,
    state: "closed",
    closedAt: "2026-10-01",
    disposition: { type: "superseded" },
  });
  // REST spells close reasons in lower case, the CLI's GraphQL fields in upper case.
  const dispositionOf = (stateReason: unknown) => {
    const issue = parseIssueResponse({
      ...fields,
      state: "CLOSED",
      closedAt: "2026-10-01",
      stateReason,
    });
    return issue.state === "closed" ? issue.disposition.type : null;
  };
  expect(dispositionOf("NOT_PLANNED")).toBe("superseded");
  expect(dispositionOf("COMPLETED")).toBe("fixed");
  expect(dispositionOf("completed")).toBe("fixed");
  expect(dispositionOf("DUPLICATE")).toBe("duplicate");
  // Issues closed before GitHub recorded close reasons were closed as done.
  expect(dispositionOf(null)).toBe("fixed");
  expect(dispositionOf("")).toBe("fixed");
  // A close reason the reporter does not know fails instead of reopening by default.
  expect(() => dispositionOf("reopened")).toThrow("Unknown close reason");
  expect(() => dispositionOf("wontfix")).toThrow("Unknown close reason");
  expect(() => dispositionOf(3)).toThrow("Unknown close reason");
  // An open issue's close reason ("reopened") does not apply.
  expect(
    parseIssueResponse({
      ...fields,
      state: "open",
      closed_at: null,
      state_reason: "reopened",
    }),
  ).toEqual({ ...fields, state: "open", closedAt: null });
  // REST spells the creation time `created_at`; one without it is refused.
  const { createdAt, ...rest } = fields;
  expect(
    parseIssueResponse({
      ...rest,
      created_at: createdAt,
      state: "open",
      closed_at: null,
    }),
  ).toEqual({ ...fields, state: "open", closedAt: null });
  expect(() =>
    parseIssueResponse({ ...rest, state: "open", closed_at: null }),
  ).toThrow("Invalid GitHub issue fields");
  expect(
    parseCommentPages([[{ body: "Duplicate of #7" }], [{ body: "later" }]]),
  ).toEqual(["Duplicate of #7", "later"]);
  expect(() => parseCommentPages([[{ body: null }]])).toThrow();
  expect(() => parseCommentPages({})).toThrow();
  expect(() => parseIssueResponse({ ...fields, state: "unknown" })).toThrow();
  expect(() =>
    parseIssueResponse({ ...fields, number: "20", state: "open" }),
  ).toThrow();
});

test("paginated issue responses fail before matching malformed issue data", () => {
  expect(parseIssuePages([])).toEqual([]);
  expect(() => parseIssuePages({})).toThrow();
  expect(() => parseIssuePages([{}])).toThrow();
  expect(() => parseIssuePages([[{ number: "20" }]])).toThrow();
  const issue = {
    number: 20,
    title: "Standing report",
    body: "Evidence",
    createdAt: "2026-10-01T00:00:00Z",
    state: "open",
    closed_at: null,
  };
  expect(parseIssuePages([[issue], [issue]])).toHaveLength(2);
});

test("the latest close event supplies the commit used for recurrence checks", () => {
  const first = "1".repeat(40);
  const latest = "2".repeat(40);
  expect(
    parseClosingCommitPages([
      [
        { event: "closed", commit_id: first },
        { event: "reopened", commit_id: null },
      ],
      [{ event: "closed", commit_id: latest }],
    ]),
  ).toBe(latest);
  expect(
    parseClosingCommitPages([[{ event: "closed", commit_id: null }]]),
  ).toBeNull();
  expect(parseClosingCommitPages([[{ event: "commented" }]])).toBeNull();
  expect(() => parseClosingCommitPages({})).toThrow(
    "Invalid GitHub issue event pages",
  );
  expect(() =>
    parseClosingCommitPages([[{ event: "closed", commit_id: "short" }]]),
  ).toThrow("Invalid GitHub closing commit");
});

test("failure records retain the deepest comparison diff without terminal styling", () => {
  const comparison = new Error(
    "\u001b[31mexpect(received).toEqual(expected)\u001b[0m\n\n- Expected field: before\n+ Received field: after",
  );
  const wrapper = new Error("Generated flow failed", { cause: comparison });
  const record = failureRecord(marker(11, comparison.message), wrapper);
  expect(record.error).toContain("- Expected field: before");
  expect(record.error).toContain("+ Received field: after");
  expect(record.error).not.toContain("\u001b");
});

test("a second signature in one invariant edits the open class issue", async () => {
  const issues: Issue[] = [];
  const created: number[] = [];
  const edited: number[] = [];
  const store = {
    list: async () => issues,
    create: async (title: string, body: string) => {
      const issue = {
        number: 1,
        title,
        body,
        createdAt: "2026-10-01T00:00:00Z",
        state: "open",
        closedAt: null,
      } satisfies Issue;
      issues.push(issue);
      created.push(issue.number);
      return issue;
    },
    edit: async (number: number, body: string) => {
      const issue = issues.find((item) => item.number === number);
      if (issue === undefined) throw new Error("missing issue");
      issue.body = body;
      edited.push(number);
    },
    reopen: async () => {},
  } satisfies IssueStore;
  const make = (seed: number, testName: string): Finding => {
    const error = new Error(
      `step ${seed}: comment ${JSON.stringify(testName)} outlived the block it anchored`,
    );
    const record = failureRecord(
      failureMarker({
        test: testName,
        seed,
        repro: `bun replay.ts ${seed}`,
        failure: error,
      }),
      error,
    );
    return { record, records: [record], seeds: [seed] };
  };
  const classContext = runContext(800);
  await fileClasses({
    findings: [make(1, "consumer flow comments / direct")],
    context: classContext,
    store,
    known: new Map(),
  });
  await fileClasses({
    findings: [make(2, "consumer flow tables / tracked-changes")],
    context: classContext,
    store,
    known: new Map(),
  });
  expect(created).toEqual([1]);
  expect(edited).toEqual([1]);
  expect(issues.at(0)?.body).toContain("| comments |");
  expect(issues.at(0)?.body).toContain("| tables |");
});

test("an absent class keeps its regression note and legacy report", async () => {
  const issues: Issue[] = [];
  const store = {
    list: async () => issues,
    create: async (title: string, body: string) => {
      const issue = {
        number: 1,
        title,
        body,
        createdAt: "2026-10-01T00:00:00Z",
        state: "open",
        closedAt: null,
      } satisfies Issue;
      issues.push(issue);
      return issue;
    },
    edit: async (number: number, body: string) => {
      const issue = issues.find((item) => item.number === number);
      if (issue === undefined) throw new Error("missing issue");
      issue.body = body;
    },
    reopen: async () => {},
  } satisfies IssueStore;
  const finding = flowFinding(1, "deleteBlock");
  await fileClasses({ findings: [finding], context, store, known: new Map() });
  const issue = issues.at(0);
  if (issue === undefined || issue.body === null)
    throw new Error("missing issue body");
  issue.body = `${issue.body.replace(
    "\n\n| Fingerprint",
    "\nRegressed: preserved regression evidence.\n\n| Fingerprint",
  )}\n\n<details><summary>Legacy report</summary>\n\nPreserved reproduction evidence.\n\n<details><summary>Nested evidence</summary>\n\nNested reproduction.\n\n</details>\n\n</details>`;
  const failure = /^Failure: .*$/mu.exec(issue.body)?.at(0);

  await fileClasses({
    findings: [],
    context: runContext(124),
    store,
    known: new Map(),
  });

  expect(issue.body).toContain("Regressed: preserved regression evidence.");
  expect(issue.body).toContain("Preserved reproduction evidence.");
  expect(issue.body).toContain("Nested reproduction.");
  expect(/^Failure: .*$/mu.exec(issue.body ?? "")?.at(0)).toBe(failure);
});

test("a class filed before signatures were tracked turns quiet only on clean runs of a lane that reproduced it, and never closes", async () => {
  const issues: Issue[] = [];
  const quiet = new Set<number>();
  const store = {
    list: async () => issues,
    create: async (title: string, body: string) => {
      const issue = {
        number: 1,
        title,
        body,
        createdAt: "2026-10-01T00:00:00Z",
        state: "open",
        closedAt: null,
      } satisfies Issue;
      issues.push(issue);
      return issue;
    },
    edit: async (number: number, body: string) => {
      const issue = issues.find((item) => item.number === number);
      if (issue === undefined) throw new Error("missing issue");
      issue.body = body;
    },
    reopen: async () => {},
    label: async (number: number, name: string, present: boolean) => {
      if (name !== QUIET_LABEL.name) throw new Error("unexpected label");
      if (present) quiet.add(number);
      else quiet.delete(number);
    },
  } satisfies IssueStore;
  await fileClasses({
    findings: [flowFinding(1, "deleteBlock")],
    context,
    store,
    known: new Map(),
  });
  const issue = issues.at(0);
  if (issue === undefined || issue.body === null)
    throw new Error("missing issue body");
  issue.body = issue.body.replace(
    /<!-- fuzz-class-state (\{[^\n]*\}) -->/u,
    (_, json: string) => {
      const { signatures: _signatures, ...legacy } = JSON.parse(json) as Record<
        string,
        unknown
      >;
      return `<!-- fuzz-class-state ${JSON.stringify(legacy)} -->`;
    },
  );

  // Its originating lane is unknown, so clean runs of another lane prove nothing.
  const unrelated = { lane: "continuous-fuzz" };
  for (let run = 200; run < 214; run += 1) {
    await fileClasses({
      findings: [],
      context: runContext(run, unrelated),
      store,
      known: new Map(),
    });
  }
  expect(quiet.has(1)).toBe(false);

  await fileClasses({
    findings: [flowFinding(1, "deleteBlock")],
    context: runContext(300, unrelated),
    store,
    known: new Map(),
  });
  for (let run = 301; run < 307; run += 1) {
    await fileClasses({
      findings: [],
      context: runContext(run, unrelated),
      store,
      known: new Map(),
    });
  }
  expect(quiet.has(1)).toBe(false);
  await fileClasses({
    findings: [],
    context: runContext(307, unrelated),
    store,
    known: new Map(),
  });
  expect(quiet.has(1)).toBe(true);
  expect(issue.state).toBe("open");
  expect(issue.body).toContain("Quiet: every lane that saw it ran clean");

  // Seen again: it recurred, and it is no longer quiet.
  await fileClasses({
    findings: [flowFinding(1, "deleteBlock")],
    context: runContext(400, unrelated),
    store,
    known: new Map(),
  });
  expect(quiet.has(1)).toBe(false);
  expect(issue.body).toContain("Recurrences: 1");
});

test("a cancelled run is a valid result that files nothing", () => {
  const result = expectExited(
    runChild(
      [
        "bun",
        "scripts/fuzz-failure-issues.ts",
        "--dry-run",
        "--lane",
        "nightly-swarm-fuzz",
        "--result",
        "cancelled",
        "--trigger",
        "scheduled",
      ],
      { cwd: path.join(import.meta.dir, "..") },
    ),
  );
  expect(result.exitCode).toBe(0);
  expect(result.stdout).not.toContain("===");
});

test("a run that failed without findings never counts as clean", async () => {
  const issues: Issue[] = [];
  const quiet = new Set<number>();
  const store = {
    list: async () => issues,
    create: async (title: string, body: string) => {
      const issue = {
        number: issues.length + 1,
        title,
        body,
        createdAt: "2026-10-01T00:00:00Z",
        state: "open",
        closedAt: null,
      } satisfies Issue;
      issues.push(issue);
      return issue;
    },
    edit: async (number: number, body: string) => {
      const issue = issues.find((item) => item.number === number);
      if (issue === undefined) throw new Error("missing issue");
      issue.body = body;
    },
    reopen: async () => {},
    label: async (number: number, _name: string, present: boolean) => {
      if (present) quiet.add(number);
    },
  } satisfies IssueStore;
  await fileClasses({
    findings: [flowFinding(1, "deleteBlock")],
    context,
    store,
    known: new Map(),
  });
  const before = issues.at(0)?.body;
  for (let run = 500; run < 500 + AUTO_CLOSE_CLEAN_RUNS * 2; run += 1) {
    await fileClasses({
      findings: brokenRunFindings(context.lane, `${RUN}${run}`),
      context: runContext(run),
      store,
      known: new Map(),
      countsClean: false,
    });
  }
  expect(issues.at(0)?.body).toBe(before);
  expect(quiet.size).toBe(0);
  // Each broken lane is one bucket of its own.
  expect(issues).toHaveLength(2);
  expect(issues.at(1)?.body).toContain("fuzz-lane/nightly-swarm-fuzz");
});

test("reproducing one fingerprint of a legacy class keeps it from turning quiet", async () => {
  const issues: Issue[] = [];
  const quiet = new Set<number>();
  const store = {
    list: async () => issues,
    create: async (title: string, body: string) => {
      const issue = {
        number: 1,
        title,
        body,
        createdAt: "2026-10-01T00:00:00Z",
        state: "open",
        closedAt: null,
      } satisfies Issue;
      issues.push(issue);
      return issue;
    },
    edit: async (number: number, body: string) => {
      const issue = issues.find((item) => item.number === number);
      if (issue === undefined) throw new Error("missing issue");
      issue.body = body;
    },
    reopen: async () => {},
    label: async (number: number, name: string, present: boolean) => {
      if (name !== QUIET_LABEL.name) throw new Error("unexpected label");
      if (present) quiet.add(number);
      else quiet.delete(number);
    },
  } satisfies IssueStore;
  const reproduced = flowFinding(1, "deleteBlock");
  // Another fixture: another fingerprint of the same root cause.
  const historical = flowFinding(2, "deleteBlock", undefined, "lists");
  await fileClasses({
    findings: [reproduced, historical],
    context,
    store,
    known: new Map(),
  });
  expect(issues).toHaveLength(1);
  const issue = issues.at(0);
  if (issue === undefined || issue.body === null)
    throw new Error("missing issue body");
  issue.body = issue.body.replace(
    /<!-- fuzz-class-state (\{[^\n]*\}) -->/u,
    (_, json: string) => {
      const { signatures: _signatures, ...legacy } = JSON.parse(json) as Record<
        string,
        unknown
      >;
      return `<!-- fuzz-class-state ${JSON.stringify(legacy)} -->`;
    },
  );

  await fileClasses({
    findings: [reproduced],
    context: runContext(400),
    store,
    known: new Map(),
  });
  for (let run = 401; run < 401 + AUTO_CLOSE_CLEAN_RUNS * 2; run += 1) {
    await fileClasses({
      findings: [],
      context: runContext(run),
      store,
      known: new Map(),
    });
  }
  expect(quiet.has(1)).toBe(false);
  expect(issue.state).toBe("open");
});

const fixtureLog = readFileSync(
  new URL("./fixtures/fuzz-failures.log", import.meta.url),
  "utf8",
);
const fixtureMarkers = extractFailureMarkers(fixtureLog);
const fixtureFindings = collectFindings([], fixtureMarkers);
const RUN = "https://github.com/example/project/actions/runs/";
const runContext = (
  run: number,
  overrides: Partial<Pick<Context, "lane" | "sha" | "trigger">> = {},
): Context => ({
  runUrl: `${RUN}${run}`,
  sha: overrides.sha ?? null,
  source: "test",
  date: "",
  lane: overrides.lane ?? "nightly-swarm-fuzz",
  trigger: overrides.trigger ?? RUN_TRIGGER.scheduled,
});
const context = runContext(123);

const CLOSED_AS = {
  completed: { type: "fixed" },
  not_planned: { type: "superseded" },
  duplicate: { type: "duplicate" },
} as const satisfies Record<CloseReason, { type: string }>;

const fakeClient = (
  initial: Issue[] = [],
  closingCommits: ReadonlyMap<number, string | null> = new Map(),
) => {
  const issues = [...initial];
  const creates: IssueContent[] = [];
  const edits: { number: number; content: IssueContent }[] = [];
  const reopens: number[] = [];
  const closes: { number: number; reason: CloseReason }[] = [];
  const replace = (number: number, update: (issue: Issue) => Issue): void => {
    const index = issues.findIndex((issue) => issue.number === number);
    const issue = issues.at(index);
    if (issue === undefined) throw new Error(`Unknown issue #${number}`);
    issues[index] = update(issue);
  };
  const store = {
    list: () => Promise.resolve(issues.map((issue) => ({ ...issue }))),
    create: (title, body) => {
      const issue = {
        number: issues.length + 1,
        title,
        body,
        createdAt: "2026-10-01T00:00:00Z",
        state: "open",
        closedAt: null,
      } satisfies Issue;
      creates.push({ title, body });
      issues.push(issue);
      return Promise.resolve(issue);
    },
    edit: (number, content) => {
      edits.push({ number, content });
      replace(number, (issue) => ({ ...issue, ...content }));
      return Promise.resolve();
    },
    reopen: (number) => {
      reopens.push(number);
      replace(number, ({ title, body, createdAt }) => ({
        number,
        title,
        body,
        createdAt,
        state: "open",
        closedAt: null,
      }));
      return Promise.resolve();
    },
    close: (number, reason) => {
      closes.push({ number, reason });
      replace(number, ({ title, body, createdAt }) => ({
        number,
        title,
        body,
        createdAt,
        state: "closed",
        closedAt: "2026-10-17T00:00:00Z",
        disposition: CLOSED_AS[reason],
      }));
      return Promise.resolve();
    },
    closingCommit: (number) =>
      Promise.resolve(closingCommits.get(number) ?? null),
  } satisfies SignatureIssueStore;
  return { store, issues, creates, edits, reopens, closes };
};

const stateOf = (issue: Issue | undefined) => {
  if (issue === undefined) throw new Error("Missing issue");
  const state = parseSignatureState(issue);
  if (state === null)
    throw new Error(`Issue #${issue.number} has no signature state`);
  return state;
};

const flowFinding = (
  seed: number,
  flow: string,
  message = "step 3: no comment",
  fixture = "comments",
) => {
  const failure = new Error(message);
  const record = failureRecord(
    failureMarker({
      test: `consumer flow ${fixture} / suggested`,
      seed,
      repro: `FOLIO_SCENARIO_SEED=${seed} bun scripts/consumer-scenarios.ts`,
      failure,
      flow,
    }),
    failure,
  );
  return { record, seeds: [seed], records: [record] } satisfies Finding;
};

test("a new signature opens one issue for every fingerprint and seed that share it", async () => {
  const findings = [
    flowFinding(1, "deleteBlock"),
    flowFinding(2, "deleteBlock+insertAfterBlock"),
    flowFinding(3, "commentOnBlock > accept all"),
  ];
  expect(
    new Set(findings.map(({ record }) => record.marker.fingerprint)).size,
  ).toBe(3);
  const fake = fakeClient();
  const { filed, closed } = await fileFindings({
    findings,
    context,
    store: fake.store,
  });
  expect(fake.creates).toHaveLength(1);
  expect(fake.edits).toHaveLength(0);
  expect(closed).toEqual([]);
  expect(filed.map(({ issue }) => issue)).toEqual(["#1", "#1", "#1"]);
  const first = findings.at(0);
  if (first === undefined) throw new Error("Missing finding");
  const signature = signatureOf(first.record.marker);
  expect(fake.creates.at(0)?.title).toBe(
    `Fuzz failure [${signature.id}]: consumer flow comments / suggested: no comment`,
  );
  const state = stateOf(fake.issues.at(0));
  expect(state.signature).toEqual(signature);
  expect(state.occurrences).toBe(3);
  expect(state.seeds).toEqual([1, 2, 3]);
  expect(state.lanes).toEqual([
    { lane: "nightly-swarm-fuzz", lastRun: `${RUN}123`, cleanRuns: 0 },
  ]);
  expect(state.lastSeen).toEqual({
    lane: "nightly-swarm-fuzz",
    run: `${RUN}123`,
  });
  expect(state.repro.command).toContain("--seed '1'");
  expect(state.repro.command).not.toContain("FOLIO_SCENARIO_");
});

test("signatures split by flow, mode and failure class, never by seed or label text", () => {
  const of = (name: string, assertion: string) =>
    signatureOf({ test: name, assertion }).id;
  const flow = "consumer flow directNumbered / tracked-changes";
  expect(of(flow, "Missing numbering format for displayed label (<n>)")).toBe(
    of(flow, "Missing numbering format for displayed label •"),
  );
  expect(
    of(
      flow,
      "[batchSequential] the batch (direct: deleteBlock) leaves otherwise",
    ),
  ).toBe(
    of(
      flow,
      "[batchSequential] the batch (direct: replaceBlock, insertTableRow) leaves otherwise",
    ),
  );
  expect(of(flow, "block texts differ:")).not.toBe(of(flow, "comment"));
  expect(of(flow, "comment")).not.toBe(
    of("consumer flow directNumbered / direct", "comment"),
  );
  expect(of(flow, "comment")).not.toBe(
    of("consumer flow lists / tracked-changes", "comment"),
  );
  const fixtureSignatures = new Set(
    fixtureMarkers.map((item) => signatureOf(item).id),
  );
  expect(fixtureSignatures.size).toBeLessThanOrEqual(
    new Set(fixtureMarkers.map(({ fingerprint }) => fingerprint)).size,
  );
});

test("fixture findings file one issue per signature, each exactly once", async () => {
  const fake = fakeClient();
  const { filed } = await fileFindings({
    findings: fixtureFindings,
    context,
    store: fake.store,
  });
  const signatures = new Set(
    fixtureMarkers.map((item) => signatureOf(item).id),
  );
  expect(fake.creates).toHaveLength(signatures.size);
  expect(
    new Set(fake.issues.map((issue) => stateOf(issue).signature.id)),
  ).toEqual(signatures);
  expect(new Set(filed.map(({ fingerprint }) => fingerprint))).toEqual(
    new Set(fixtureMarkers.map(({ fingerprint }) => fingerprint)),
  );
  const again = await fileFindings({
    findings: fixtureFindings,
    context,
    store: fake.store,
  });
  expect(fake.creates).toHaveLength(signatures.size);
  expect(fake.edits).toHaveLength(0);
  expect(again.filed).toEqual(filed);
});

test("a repeat signature updates its issue in place with the run's seeds and count", async () => {
  const fake = fakeClient();
  await fileFindings({
    findings: [flowFinding(1, "deleteBlock"), flowFinding(2, "replaceBlock")],
    context,
    store: fake.store,
  });
  await fileFindings({
    findings: [
      flowFinding(2, "replaceBlock"),
      flowFinding(5, "insertAfterBlock"),
    ],
    context: runContext(124, {
      trigger: RUN_TRIGGER.manual,
      lane: "continuous-fuzz",
    }),
    store: fake.store,
  });
  expect(fake.creates).toHaveLength(1);
  expect(fake.edits.map(({ number }) => number)).toEqual([1]);
  expect(fake.reopens).toEqual([]);
  const state = stateOf(fake.issues.at(0));
  expect(state.occurrences).toBe(4);
  expect(state.seeds).toEqual([1, 2, 5]);
  expect(state.lastSeen).toEqual({ lane: "continuous-fuzz", run: `${RUN}124` });
  expect(state.lanes.map(({ lane }) => lane)).toEqual(["nightly-swarm-fuzz"]);
  await fileFindings({
    findings: [flowFinding(5, "insertAfterBlock")],
    context: runContext(124, {
      trigger: RUN_TRIGGER.manual,
      lane: "continuous-fuzz",
    }),
    store: fake.store,
  });
  expect(fake.edits).toHaveLength(1);
});

test("a fixed signature reopens when it recurs; one closed without a fix keeps only its own seeds", async () => {
  for (const [disposition, reopened] of [
    ["fixed", true],
    ["superseded", false],
    ["duplicate", false],
  ] as const) {
    const created = fakeClient();
    await fileFindings({
      findings: [flowFinding(1, "a")],
      context,
      store: created.store,
    });
    const issue = created.issues.at(0);
    if (issue === undefined) throw new Error("Missing issue");
    const closed = {
      ...issue,
      state: "closed",
      closedAt: "2026-10-10",
      disposition: { type: disposition },
    } as const;
    const fake = fakeClient([closed]);
    await fileFindings({
      findings: [flowFinding(9, "b")],
      context: runContext(200),
      store: fake.store,
    });
    expect(fake.reopens).toEqual(reopened ? [1] : []);
    expect(fake.creates).toHaveLength(reopened ? 0 : 1);
    expect(stateOf(fake.issues.at(0)).seeds).toEqual(reopened ? [1, 9] : [1]);
    if (reopened) continue;
    expect(stateOf(fake.issues.at(1)).seeds).toEqual([9]);
    // The seed the closure listed stays with it.
    const again = fakeClient([closed]);
    await fileFindings({
      findings: [flowFinding(1, "a")],
      context: runContext(201),
      store: again.store,
    });
    expect(again.creates).toHaveLength(0);
    expect(again.reopens).toEqual([]);
  }
});

test("a fixed signature ignores occurrences from commits before its closing commit", async () => {
  const created = fakeClient();
  await fileFindings({
    findings: [flowFinding(1, "a")],
    context,
    store: created.store,
  });
  const issue = created.issues.at(0);
  if (issue === undefined) throw new Error("Missing issue");
  const closingCommit = "2".repeat(40);
  const runCommit = "1".repeat(40);
  const fake = fakeClient(
    [
      {
        ...issue,
        state: "closed",
        closedAt: "2026-10-20",
        disposition: { type: "fixed" },
      },
    ],
    new Map([[1, closingCommit]]),
  );
  const ancestry: [string, string][] = [];

  const result = await fileFindings({
    findings: [flowFinding(9, "b")],
    context: runContext(200, { sha: runCommit }),
    store: fake.store,
    isAncestor: (ancestor, descendant) => {
      ancestry.push([ancestor, descendant]);
      return Promise.resolve(false);
    },
  });

  expect(ancestry).toEqual([[closingCommit, runCommit]]);
  expect(fake.reopens).toEqual([]);
  expect(fake.edits).toEqual([]);
  expect(fake.creates).toEqual([]);
  expect(stateOf(fake.issues.at(0))).toEqual(stateOf(issue));
  expect(result.filed).toEqual([
    { fingerprint: flowFinding(9, "b").record.marker.fingerprint, issue: null },
  ]);
});

test("a fixed signature reopens for a run commit containing its closing commit", async () => {
  const created = fakeClient();
  await fileFindings({
    findings: [flowFinding(1, "a")],
    context,
    store: created.store,
  });
  const issue = created.issues.at(0);
  if (issue === undefined) throw new Error("Missing issue");
  const fake = fakeClient(
    [
      {
        ...issue,
        state: "closed",
        closedAt: "2026-10-20",
        disposition: { type: "fixed" },
      },
    ],
    new Map([[1, "2".repeat(40)]]),
  );

  await fileFindings({
    findings: [flowFinding(9, "b")],
    context: runContext(200, { sha: "3".repeat(40) }),
    store: fake.store,
    isAncestor: () => Promise.resolve(true),
  });

  expect(fake.reopens).toEqual([1]);
  expect(fake.edits).toHaveLength(1);
  expect(stateOf(fake.issues.at(0)).seeds).toEqual([1, 9]);
});

test("a fixed signature closed without a closing commit keeps reopening", async () => {
  const created = fakeClient();
  await fileFindings({
    findings: [flowFinding(1, "a")],
    context,
    store: created.store,
  });
  const issue = created.issues.at(0);
  if (issue === undefined) throw new Error("Missing issue");
  const fake = fakeClient([
    {
      ...issue,
      state: "closed",
      closedAt: "2026-10-20",
      disposition: { type: "fixed" },
    },
  ]);

  await fileFindings({
    findings: [flowFinding(9, "b")],
    context: runContext(200, { sha: "3".repeat(40) }),
    store: fake.store,
    isAncestor: () => {
      throw new Error("manual closures must not run the ancestry check");
    },
  });

  expect(fake.reopens).toEqual([1]);
  expect(stateOf(fake.issues.at(0)).seeds).toEqual([1, 9]);
});

test(`a signature counts ${AUTO_CLOSE_CLEAN_RUNS} consecutive clean scheduled runs and still never closes`, async () => {
  const fake = fakeClient();
  await fileFindings({
    findings: [flowFinding(1, "a")],
    context,
    store: fake.store,
  });
  const clean = (
    run: number,
    overrides: Partial<Pick<Context, "lane" | "trigger">> = {},
  ) =>
    fileFindings({
      findings: [],
      context: runContext(run, overrides),
      store: fake.store,
    });
  for (let run = 1; run < AUTO_CLOSE_CLEAN_RUNS; run += 1) {
    expect((await clean(1000 + run)).closed).toEqual([]);
    await clean(1000 + run);
    await clean(2000 + run, { trigger: RUN_TRIGGER.manual });
    await clean(3000 + run, { lane: "nightly-property-test" });
  }
  expect(stateOf(fake.issues.at(0)).lanes.at(0)?.cleanRuns).toBe(
    AUTO_CLOSE_CLEAN_RUNS - 1,
  );
  expect(fake.issues.at(0)?.state).toBe("open");
  await fileFindings({
    findings: [flowFinding(2, "b")],
    context: runContext(4000),
    store: fake.store,
  });
  expect(stateOf(fake.issues.at(0)).lanes.at(0)?.cleanRuns).toBe(0);
  for (let run = 1; run < AUTO_CLOSE_CLEAN_RUNS; run += 1)
    await clean(5000 + run);
  expect((await clean(6000)).closed).toEqual([]);
  expect(resolved(stateOf(fake.issues.at(0)))).toBe(true);
  expect(fake.closes).toEqual([]);
  expect(fake.issues.at(0)?.state).toBe("open");
  // A fix closes it; the same signature reopens it.
  const fixed = fake.issues.at(0);
  if (fixed === undefined) throw new Error("Missing issue");
  fake.issues[0] = {
    ...fixed,
    state: "closed",
    closedAt: "2026-10-20",
    disposition: { type: "fixed" },
  };
  await fileFindings({
    findings: [flowFinding(3, "c")],
    context: runContext(7000),
    store: fake.store,
  });
  expect(fake.reopens).toEqual([1]);
  expect(fake.creates).toHaveLength(1);
});

test("a signature seen by several lanes is quiet only once every lane ran clean, and never closes", async () => {
  const fake = fakeClient();
  await fileFindings({
    findings: [flowFinding(1, "a")],
    context,
    store: fake.store,
  });
  const other = { lane: "nightly-property-test" };
  await fileFindings({
    findings: [flowFinding(2, "a")],
    context: runContext(124, other),
    store: fake.store,
  });
  const clean = (run: number, lane: string) =>
    fileFindings({
      findings: [],
      context: runContext(run, { lane }),
      store: fake.store,
    });
  for (let run = 0; run < AUTO_CLOSE_CLEAN_RUNS; run += 1)
    await clean(1000 + run, "nightly-swarm-fuzz");
  expect(fake.closes).toEqual([]);
  expect(resolved(stateOf(fake.issues.at(0)))).toBe(false);
  for (let run = 0; run < AUTO_CLOSE_CLEAN_RUNS; run += 1)
    await clean(2000 + run, other.lane);
  expect(resolved(stateOf(fake.issues.at(0)))).toBe(true);
  expect(fake.closes).toEqual([]);
});

test("only scheduled runs register a lane; a merge-group repro never blocks closing", async () => {
  const fake = fakeClient();
  await fileFindings({
    findings: [flowFinding(1, "a")],
    context: runContext(1, {
      trigger: RUN_TRIGGER.mergeGroup,
      lane: "merge-queue-replay",
    }),
    store: fake.store,
  });
  expect(stateOf(fake.issues.at(0)).lanes).toEqual([]);
  for (let run = 0; run < AUTO_CLOSE_CLEAN_RUNS * 2; run += 1) {
    await fileFindings({
      findings: [],
      context: runContext(100 + run),
      store: fake.store,
    });
  }
  expect(fake.closes).toEqual([]);
  expect(fake.edits).toHaveLength(0);
});

const lane = fc.stringMatching(/^[a-z0-9][a-z0-9-]{0,12}$/u);
const freeText = fc.string({ maxLength: 120 });
const signatureState = fc
  .record({
    test: freeText,
    failure: freeText,
    occurrences: fc.nat(),
    seeds: fc.uniqueArray(fc.integer({ min: -(2 ** 31), max: 2 ** 31 }), {
      maxLength: MAX_LISTED_SEEDS,
    }),
    lastSeen: fc.record({ lane, run: freeText }),
    lanes: fc.uniqueArray(
      fc.record({ lane, lastRun: freeText, cleanRuns: fc.nat({ max: 99 }) }),
      {
        selector: ({ lane: name }) => name,
        maxLength: 4,
      },
    ),
    assertion: fc.oneof(
      fc.string({ maxLength: 120 }),
      fc
        .tuple(
          lane,
          freeText,
          fc.nat({ max: 99 }),
          fc.string({ maxLength: 40 }),
        )
        .map(
          ([name, at, count, tail]) =>
            `| ${name} | ${at} | ${count} |\n${tail}`,
        ),
    ),
    seed: fc.integer({ min: -(2 ** 31), max: 2 ** 31 }),
    command: fc.string({ minLength: 1, maxLength: 120 }),
  })
  .map(
    ({
      test: name,
      failure,
      occurrences,
      seeds,
      lastSeen,
      lanes,
      assertion,
      seed,
      command,
    }) =>
      ({
        signature: signatureOf({ test: name, assertion: failure }),
        occurrences,
        seeds,
        lastSeen,
        lanes,
        assertion,
        repro: { seed, command },
      }) satisfies SignatureState,
  );

test(
  "a signature issue body round-trips its state",
  () => {
    assertProperty(
      fc.property(signatureState, (state) => {
        const { body } = renderSignatureIssue(state);
        expect(parseSignatureState({ number: 1, body })).toEqual(state);
        expect(body.length).toBeLessThan(65_536);
      }),
      { numRuns: 200, id: "a signature issue body round-trips its state" },
    );
  },
  propertyTestTimeout(5_000),
);

test("markdown-significant signature fields round-trip without changing text", () => {
  const state: SignatureState = {
    signature: signatureOf({ test: "•", assertion: "- >" }),
    occurrences: 1,
    seeds: [1],
    lastSeen: { lane: "a", run: "a:a" },
    lanes: [{ lane: "a", lastRun: "| a | a:a | 0 |\n", cleanRuns: 0 }],
    assertion: "| a | a:a | 0 |\n",
    repro: { seed: 1, command: " " },
  };
  const { body } = renderSignatureIssue(state);

  expect(parseSignatureState({ number: 1, body })).toEqual(state);
  expect(body).toContain('Test: "•"');
  expect(body).toContain('"\\u007c a \\u007c a:a \\u007c 0 \\u007c\\n"');
});

test.each([
  [
    "normalized text",
    "legacy  test\nname",
    "legacy\tfailure",
    "https://example.test/runs/1",
    "legacy failure",
  ],
  [
    "quoted failure",
    "example",
    '"failure"',
    "https://example.test/runs/2",
    "legacy failure",
  ],
  [
    "JSON-looking fields and run URL",
    '"example"',
    '"failure"',
    '"https://example.test/runs/3"',
    "legacy failure",
  ],
  [
    "the format marker inside its assertion",
    '"example"',
    '"failure"',
    "https://example.test/runs/4",
    "before\n<!-- fuzz-issue-format: 2 -->\nafter",
  ],
])(
  "a previous-renderer body with %s is read and rewritten canonically",
  (_, testName, failure, run, assertion) => {
    const state: SignatureState = {
      signature: signatureOf({ test: testName, assertion: failure }),
      occurrences: 2,
      seeds: [3, 5],
      lastSeen: { lane: "nightly", run },
      lanes: [{ lane: "nightly", lastRun: run, cleanRuns: 0 }],
      assertion,
      repro: { seed: 5, command: "bun test legacy" },
    };
    // This is the exact free-text normalization used by the previous renderer.
    const previousLine = (value: string): string =>
      value.replaceAll(/\s+/gu, " ").trim();
    const legacyBody = [
      `Signature: ${state.signature.id}`,
      `Test: ${previousLine(state.signature.test)}`,
      `Failure: ${previousLine(state.signature.failure)}`,
      `Occurrences: ${state.occurrences}`,
      `Seeds: ${state.seeds.join(", ")}`,
      `Last seen: ${state.lastSeen.lane} ${previousLine(state.lastSeen.run)}`,
      "",
      "| Lane | Last run | Clean scheduled runs |",
      "| --- | --- | --- |",
      ...state.lanes.map(
        ({ lane: name, lastRun, cleanRuns }) =>
          `| ${name} | ${previousLine(lastRun)} | ${cleanRuns} |`,
      ),
      "",
      `Closes after ${AUTO_CLOSE_CLEAN_RUNS} consecutive clean scheduled runs in every lane.`,
      "",
      `Latest assertion:\n\`\`\`\n${state.assertion}\n\`\`\``,
      "",
      `Latest repro (seed ${state.repro.seed}):\n\`\`\`\n${state.repro.command}\n\`\`\``,
    ].join("\n");
    const expected = {
      ...state,
      signature: {
        ...state.signature,
        test: previousLine(state.signature.test),
        failure: previousLine(state.signature.failure),
      },
    };

    expect(parseSignatureState({ number: 1, body: legacyBody })).toEqual(
      expected,
    );
    const canonicalBody = renderSignatureIssue(expected).body;
    expect(canonicalBody).not.toBe(legacyBody);
    expect(canonicalBody).toContain("<!-- fuzz-issue-format: 2 -->");
    expect(parseSignatureState({ number: 1, body: canonicalBody })).toEqual(
      expected,
    );
  },
);

test("legacy parser census excludes every body the canonical writer produces", () => {
  const state: SignatureState = {
    signature: signatureOf({ test: '"quoted"', assertion: '"failure"' }),
    occurrences: 1,
    seeds: [],
    lastSeen: { lane: "a", run: '"run"' },
    lanes: [{ lane: "a", lastRun: '"lane run"', cleanRuns: 0 }],
    assertion: "failure",
    repro: { seed: 1, command: "replay" },
  };
  const { body } = renderSignatureIssue(state);

  expect(parseSignatureState({ number: 1, body })).toEqual(state);
  expect(() =>
    parseSignatureState({
      number: 1,
      body: body.replace(/^Failure: .*$/mu, "Failure: legacy"),
    }),
  ).toThrow("malformed signature");
});

test("bodies stay bounded for large evidence and seed sets", async () => {
  const original = fixtureMarkers.at(0);
  if (!original) throw new Error("Missing fixture marker");
  const markers = Array.from({ length: 1001 }, (_, seed) => ({
    ...original,
    seed,
    assertion: "`".repeat(100_000),
    repro: "`".repeat(100_000),
    test: "x".repeat(100_000),
  }));
  const fake = fakeClient();
  await fileFindings({
    findings: collectFindings([], markers),
    context: { ...context, runUrl: "x".repeat(100_000) },
    store: fake.store,
  });
  const issue = fake.issues.at(0);
  expect(issue?.body?.length).toBeLessThan(65_536);
  expect(issue?.title.length).toBeLessThanOrEqual(240);
  const state = stateOf(issue);
  expect(state.occurrences).toBe(1001);
  expect(state.seeds).toHaveLength(MAX_LISTED_SEEDS);
  expect(state.seeds.at(-1)).toBe(1000);
});

test("a 20 KB flow is emitted whole and its embedded JSON is unchanged", () => {
  const flow = {
    version: 1,
    steps: Array.from({ length: 800 }, (_, index) => ({
      index,
      text: `step ${index}`,
    })),
  };
  const json = JSON.stringify(flow);
  expect(json.length).toBeGreaterThan(20_000);
  const state: SignatureState = {
    signature: signatureOf({ test: "large flow", assertion: "failure" }),
    occurrences: 1,
    seeds: [41],
    lastSeen: { lane: "nightly", run: "local:test" },
    lanes: [],
    assertion: "failure",
    repro: {
      seed: 41,
      command: `bun scripts/consumer-scenarios.ts --seed 41 --flow '${json}' -- flow-corpus.test.ts`,
    },
  };
  const { body } = renderSignatureIssue(state);
  const embedded = /--flow '([^']+)'/u.exec(body)?.at(1);
  expect(JSON.parse(embedded ?? "null")).toEqual(flow);
  expect(parseSignatureState({ number: 1, body })?.repro.command).toBe(
    state.repro.command,
  );
});

test("a huge assertion yields to the whole repro while the issue stays bounded", () => {
  const state: SignatureState = {
    signature: signatureOf({ test: "huge assertion", assertion: "failure" }),
    occurrences: 1,
    seeds: [42],
    lastSeen: { lane: "nightly", run: "local:test" },
    lanes: [],
    assertion: "assertion ".repeat(20_000),
    repro: {
      seed: 42,
      command: `bun scripts/consumer-scenarios.ts --seed 42 --flow '${"x".repeat(20_000)}'`,
    },
  };
  const { body } = renderSignatureIssue(state);
  expect(body.length).toBeLessThan(65_536);
  expect(body).toContain(state.repro.command);
  expect(body).toMatch(/… \(\d+ more characters\)/u);
});

test("an over-limit repro substitutes its flow but preserves every replay setting", () => {
  const state: SignatureState = {
    signature: signatureOf({ test: "oversized repro", assertion: "failure" }),
    occurrences: 1,
    seeds: [43],
    lastSeen: { lane: "nightly", run: "local:test" },
    lanes: [],
    assertion: "failure",
    repro: { seed: 43, command: "" },
  };
  const uniqueTail = "END-OF-OVERSIZED-REPRO";
  state.repro = {
    seed: 43,
    command: `bun scripts/consumer-scenarios.ts --seed 43 --relations 'preserve-comments' --relations-depth 3 --flow '${"x".repeat(70_000)}${uniqueTail}' -- flow-corpus.test.ts`,
  };
  const { body } = renderSignatureIssue(state);
  expect(body.length).toBeLessThan(65_536);
  expect(body).toContain(`findings/${state.signature.id}-43.flow.json`);
  expect(body).not.toContain(uniqueTail);
  expect(body).not.toContain("x".repeat(1_000));
  expect(body).toContain("--relations 'preserve-comments'");
  expect(body).toContain("--relations-depth 3");
  expect(body).toContain("-- flow-corpus.test.ts");
});

test("every legacy filer replay template is converted to CLI flags", () => {
  const templates = [
    "FOLIO_SCENARIO_SEED=1 FOLIO_SCENARIO_FUZZ_STEPS=2 FOLIO_SCENARIO_FUZZ_RUNS=3 FOLIO_SCENARIO_COLLISION_RUNS=4 FOLIO_SCENARIO_SWARM=1 bun scripts/consumer-scenarios.ts -- fuzz.test.ts",
    `FOLIO_SCENARIO_FLOW='{"steps":[]}' FOLIO_SCENARIO_PUBLIC_CORPUS_DIR='/tmp/corpus' bun scripts/consumer-scenarios.ts -- flow-corpus.test.ts`,
  ];
  for (const template of templates)
    expect(cliRepro(template)).not.toContain("FOLIO_SCENARIO_");
});

const replayArgv = (command: string): string[] =>
  (shellWords(command) ?? []).map(({ value }) => value).slice(2);

test("legacy replay conversion follows shell quoting rules", () => {
  const doubleQuoted = cliRepro(
    'FOLIO_SCENARIO_SEED=1 bun scripts/consumer-scenarios.ts --only "^fuzz \\("',
  );
  expect(parseConsumerArgs(replayArgv(doubleQuoted), "/repo").only).toBe(
    "^fuzz \\(",
  );

  const quoted = cliRepro(
    "FOLIO_SCENARIO_SEED='1' bun scripts/consumer-scenarios.ts --only one\\ two --flow pre' literal 'mid\" quoted\"post",
  );
  expect(parseConsumerArgs(replayArgv(quoted), "/repo")).toMatchObject({
    seed: "1",
    only: "one two",
    flow: "pre literal mid quotedpost",
  });
});

test("legacy replay conversion preserves unsupported shell commands", () => {
  const commands = [
    "FOLIO_SCENARIO_SEED=1 bun scripts/consumer-scenarios.ts --only $(pattern)",
    "FOLIO_SCENARIO_SEED=1 bun scripts/consumer-scenarios.ts --only `pattern`",
    "FOLIO_SCENARIO_SEED=1 bun scripts/consumer-scenarios.ts --only 'pattern",
    "FOLIO_SCENARIO_SEED=1 bun scripts/consumer-scenarios.ts --only pattern && echo done",
    "FOLIO_SCENARIO_SEED=1 bun scripts/consumer-scenarios.ts --only pattern; echo done",
    "FOLIO_SCENARIO_SEED=1 bun scripts/consumer-scenarios.ts --only pattern | echo done",
  ];
  for (const command of commands) expect(cliRepro(command)).toBe(command);
});

test(
  "scenario shell quoting decodes every generated word",
  () => {
    assertProperty(
      fc.property(fc.array(fc.string(), { maxLength: 20 }), (values) => {
        expect(
          shellWords(values.map(shellQuote).join(" "))?.map(
            ({ value }) => value,
          ),
        ).toEqual(values);
      }),
      { numRuns: 500, id: "scenario shell quoting round trips" },
    );
  },
  propertyTestTimeout(5_000),
);

test("legacy replay conversion merges environment and CLI inputs with CLI precedence", () => {
  const converted = cliRepro(
    "FOLIO_SCENARIO_SEED=1 FOLIO_SCENARIO_FUZZ_RUNS=3 bun scripts/consumer-scenarios.ts scenario.test.ts --seed 2 --only focused",
  );

  expect(converted.match(/--seed/gu)).toHaveLength(1);
  expect(converted.match(/--runs/gu)).toHaveLength(1);
  expect(parseConsumerArgs(replayArgv(converted), "/repo")).toMatchObject({
    seed: "2",
    runs: "3",
    only: "focused",
    files: ["scenario.test.ts"],
  });
});

test("legacy environment-only and flags-only replays resolve through the shared renderer", () => {
  const environmentOnly = cliRepro(
    "FOLIO_SCENARIO_SEED=1 bun scripts/consumer-scenarios.ts --only focused",
  );
  const flagsOnly = cliRepro(
    "bun scripts/consumer-scenarios.ts --seed 2 --only focused",
  );

  expect(parseConsumerArgs(replayArgv(environmentOnly), "/repo")).toMatchObject(
    {
      seed: "1",
      only: "focused",
    },
  );
  expect(parseConsumerArgs(replayArgv(flagsOnly), "/repo")).toMatchObject({
    seed: "2",
    only: "focused",
  });
});

test(
  "converted legacy replays resolve to the runner's merged inputs",
  () => {
    const replayInputs = CONSUMER_SCENARIO_REPLAY_INPUTS.map(
      ({ env, flag }) => ({
        env,
        flag,
        option: flag
          .slice(2)
          .replaceAll(/-([a-z])/gu, (_, letter: string) =>
            letter.toUpperCase(),
          ),
      }),
    );
    const options = replayInputs.map(({ option }) => option);
    const generatedInputs = fc.dictionary(
      fc.constantFrom(...options),
      fc.stringMatching(/^\/[a-zA-Z0-9_-]{1,20}$/u),
    );
    assertProperty(
      fc.property(
        generatedInputs,
        generatedInputs,
        (environmentValues, flagValues) => {
          const environment = Object.fromEntries(
            replayInputs.flatMap(({ env, option }) =>
              environmentValues[option] === undefined
                ? []
                : [[env, environmentValues[option]]],
            ),
          );
          const environmentPrefix = Object.entries(environment)
            .map(([name, value]) => `${name}=${value}`)
            .join(" ");
          const legacyArgv = replayInputs.flatMap(({ flag, option }) =>
            flagValues[option] === undefined ? [] : [flag, flagValues[option]],
          );
          const legacy = `${environmentPrefix}${environmentPrefix === "" ? "" : " "}bun scripts/consumer-scenarios.ts --only focused ${legacyArgv.join(" ")}`;
          const converted = cliRepro(legacy);
          const resolvedBefore = consumerScenarioInputs(
            parseConsumerArgs(["--only", "focused", ...legacyArgv], "/repo"),
            environment,
          );
          const resolvedAfter = consumerScenarioInputs(
            parseConsumerArgs(replayArgv(converted), "/repo"),
            {},
          );

          expect(resolvedAfter).toEqual(resolvedBefore);
        },
      ),
      {
        numRuns: 100,
        id: "converted legacy replay inputs preserve runner resolution",
      },
    );
  },
  propertyTestTimeout(5_000),
);

test("a malformed signature body fails instead of opening a duplicate", async () => {
  const fake = fakeClient([
    {
      number: 1,
      title: "x",
      body: "Signature: 0123456789abcdef\n",
      createdAt: "2026-10-01T00:00:00Z",
      state: "open",
      closedAt: null,
    },
  ]);
  await expect(
    fileFindings({ findings: [], context, store: fake.store }),
  ).rejects.toThrow("Issue #1 has a malformed");
});

test("a failed run without markers still files one issue per lane, and stays red", () => {
  const run = (laneName: string) =>
    expectExited(
      runChild(
        [
          "bun",
          "scripts/fuzz-failure-issues.ts",
          "--dry-run",
          "--lane",
          laneName,
          "--result",
          "failure",
          "--trigger",
          "scheduled",
          "--run-url",
          "https://example.test/runs/1",
        ],
        { cwd: path.join(import.meta.dir, "..") },
      ),
    );
  const browser = run("browser");
  const output = browser.stdout;
  expect(browser.exitCode).not.toBe(0);
  expect(output).toContain("fuzz lane browser");
  expect(output).toContain("The run failed without checking anything");
  expect(output).toContain("https://example.test/runs/1");
  expect(browser.stderr).toContain("0 FOLIO_FAILURE fingerprints");
  const [first] = brokenRunFindings("browser", "a");
  const [again] = brokenRunFindings("browser", "b");
  const [other] = brokenRunFindings("cross-host", "a");
  expect(again?.record.marker.fingerprint).toBe(
    first?.record.marker.fingerprint,
  );
  expect(other?.record.marker.fingerprint).not.toBe(
    first?.record.marker.fingerprint,
  );
});

// The shape of a property runner log: package batches interleave, Bun
// annotates a failure before its `(fail)` line and repeats it in a summary.
const plainFailureLog = [
  "packages/cli: starting 1 files: src/envelope.test.ts",
  "packages/docx-core: starting 2 files: src/ops/a.property.test.ts, src/ops/b.test.ts",
  "::group::src/envelope.test.ts:",
  "(pass) envelope round-trips [1.00ms]",
  "::group::src/ops/a.property.test.ts:",
  "error: expect(received).toBe(expected)",
  "::error file=packages/docx-core/src/ops/a.property.test.ts,line=12,col=3,title=error: expect(received).toBe(expected)::Expected: false%0AReceived: true",
  "::error file=../../../.bun/install/cache/links/fast-check@4.9.0/node_modules/fast-check/lib/fast-check.js,line=2462,col=5,title=error::wrapped",
  "(fail) controls > a restored control passes [88253.11ms]",
  "::endgroup::",
  "::group::src/ops/b.test.ts:",
  "(fail) b > times out [5000.00ms]",
  "::endgroup::",
  "",
  "2 tests failed:",
  "(fail) controls > a restored control passes [88253.11ms]",
  "(fail) b > times out [5000.00ms]",
].join("\n");

test("a test that failed without a marker is read by its file and title", () => {
  expect(plainFailures(plainFailureLog)).toEqual([
    {
      file: "packages/docx-core/src/ops/a.property.test.ts",
      title: "controls > a restored control passes",
      message:
        "error: expect(received).toBe(expected)\nExpected: false\nReceived: true",
    },
    {
      file: "packages/docx-core/src/ops/b.test.ts",
      title: "b > times out",
      message: "b > times out failed",
    },
  ]);
  expect(plainFailures("(pass) fine\n 1 pass\n 0 fail")).toEqual([]);
});

test("a test that logged a marker is left to it; another failing test of its file is not", () => {
  const log = [
    "packages/docx-core: starting 1 files: src/ops/a.property.test.ts",
    "::group::src/ops/a.property.test.ts:",
    "FOLIO_FAILURE {}",
    "(fail) controls > the property converges [9.00ms]",
    "(fail) controls > a restored control passes [8.00ms]",
    "::endgroup::",
    "2 tests failed:",
    "(fail) controls > the property converges [9.00ms]",
    "(fail) controls > a restored control passes [8.00ms]",
  ].join("\n");
  expect(plainFailures(log)).toEqual([
    {
      file: "packages/docx-core/src/ops/a.property.test.ts",
      title: "controls > a restored control passes",
      message: "controls > a restored control passes failed",
    },
  ]);
});

test("a plain failure replays with its file and title quoted for the shell", () => {
  const [finding] = plainFailureFindings(
    [
      {
        file: "packages/core/src/docx/outline.property.test.ts",
        title: 'keeps `w:val="9"` and it\'s $HOME (once)',
        message: "failed",
      },
    ],
    null,
  );
  expect(finding?.record.marker.repro).toBe(
    "bun test 'packages/core/src/docx/outline.property.test.ts' -t 'keeps `w:val=\"9\"` and it'\\''s \\$HOME \\(once\\)'",
  );
});

test("a test that failed without a marker is its own class, never the lane's", () => {
  const failures = plainFailures(plainFailureLog);
  const findings = plainFailureFindings(
    failures,
    "https://example.test/runs/1",
  );
  const tests = findings.map(({ record }) => record.marker.test);
  expect(tests).toEqual([
    "packages/docx-core/src/ops/a.property.test.ts::controls > a restored control passes",
    "packages/docx-core/src/ops/b.test.ts::b > times out",
  ]);
  const classes = new Set(
    findings.map(({ record }) => record.marker.cause?.signature),
  );
  expect(classes.size).toBe(2);
  const [broken] = brokenRunFindings(
    "continuous-fuzz",
    "https://example.test/runs/1",
  );
  if (broken === undefined) throw new Error("A broken run files one finding.");
  expect(classes.has(broken.record.marker.cause?.signature)).toBe(false);
  // Another run of the same failure lands in the same class.
  const again = plainFailureFindings(failures, "https://example.test/runs/2");
  expect(again.map(({ record }) => record.marker.cause?.signature)).toEqual([
    ...classes,
  ]);
});

test("a failed run whose log names a failed test files it and does not file the lane", () => {
  const root = mkdtempSync(path.join(tmpdir(), "folio-plain-"));
  try {
    const log = path.join(root, "property-fuzz.log");
    writeFileSync(log, plainFailureLog);
    const run = expectExited(
      runChild(
        [
          "bun",
          "scripts/fuzz-failure-issues.ts",
          "--dry-run",
          "--log",
          log,
          "--lane",
          "continuous-fuzz",
          "--result",
          "failure",
          "--trigger",
          "scheduled",
          "--run-url",
          "https://example.test/runs/1",
        ],
        { cwd: path.join(import.meta.dir, "..") },
      ),
    );
    expect(run.exitCode).toBe(0);
    expect(run.stdout).toContain("controls > a restored control passes");
    expect(run.stdout).toContain("b > times out");
    expect(run.stdout).not.toContain(
      "The run failed without checking anything",
    );
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test("failed runs without markers fail; malformed marker lines carry a clear location", () => {
  expect(() =>
    requireFindings(
      collectFindings([], extractFailureMarkers("ordinary failure")),
    ),
  ).toThrow("0 FOLIO_FAILURE fingerprints");
  expect(() => requireFindings(fixtureFindings)).not.toThrow();
  for (const line of [
    "FOLIO_FAILURE {bad",
    "FOLIO_FAILURE {}",
    "FOLIO_FAILURE",
    'FOLIO_FAILURE {"fingerprint":"wrong"}',
  ]) {
    expect(() => extractFailureMarkers(`ordinary log\n${line}`)).toThrow(
      "Malformed FOLIO_FAILURE line 2",
    );
  }
});

test("artifact discovery keeps matrix logs separate and scopes shared browser artifacts", () => {
  const root = mkdtempSync(path.join(tmpdir(), "folio-report-"));
  try {
    for (const directory of [
      "long-fuzz-200",
      "long-fuzz-1000",
      "browser/fuzz-artifacts/canonical",
      "browser/fuzz-artifacts/browser",
    ]) {
      mkdirSync(path.join(root, directory), { recursive: true });
      writeFileSync(path.join(root, directory, "run.log"), fixtureLog);
    }
    const extra = marker(42, "another mismatch");
    const recordDir = path.join(root, "long-fuzz-200/findings");
    mkdirSync(recordDir, { recursive: true });
    writeFileSync(
      path.join(recordDir, "failure.json"),
      JSON.stringify(failureRecord(extra, new Error("another mismatch"))),
    );
    const all = artifactInputs(root);
    expect(all.logs).toHaveLength(4);
    expect(readFindings(all.logs, all.records)).toHaveLength(19);
    const scoped = artifactInputs(root, "**/canonical/*.log");
    expect(scoped.logs).toHaveLength(1);
    expect(scoped.records).toEqual([
      path.join(root, "browser/fuzz-artifacts/canonical"),
    ]);
    const empty = path.join(root, "empty.log");
    writeFileSync(empty, "failed before emitting a marker");
    const cli = expectExited(
      runChild(
        [
          "bun",
          "scripts/fuzz-failure-issues.ts",
          "--log",
          empty,
          "--lane",
          "nightly-swarm-fuzz",
          "--result",
          "failure",
          "--trigger",
          "scheduled",
          "--dry-run",
        ],
        { cwd: path.resolve(import.meta.dir, "..") },
      ),
    );
    expect(cli.exitCode).not.toBe(0);
    expect(cli.stderr).toContain("0 FOLIO_FAILURE fingerprints");
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test("signature issue routing label and title format stay stable", () => {
  expect(LABEL.name).toBe("fuzz-failure");
  expect(TITLE_PREFIX).toBe("Fuzz failure");
  expect(TITLE_FORMAT).toBe("Fuzz failure [<signature>]: <test>: <failure>");
});
