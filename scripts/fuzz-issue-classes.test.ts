import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  failureMarker,
  failureRecord,
} from "../test/consumer-scenarios/support/failure-fingerprints";
import { assertProperty, propertyTestTimeout } from "../test/property-testing";
import { type Evidence, uncoveredFingerprints } from "./fuzz-closure-check";
import { failureClass, upgradeClassKey } from "./fuzz-failure-class";
import {
  type Context,
  type Finding,
  parseFailureRecord,
  RUN_TRIGGER,
} from "./fuzz-failure-issues";
import {
  type Ancestry,
  AWAITING_TITLE,
  type AwaitingFamily,
  CLASS_BODY_LIMIT,
  type ClosedIssue,
  type ClosedIssueDisposition,
  familyOfIssue,
  fileClasses,
  isAwaitingIssue,
  type Issue,
  type IssueStore,
  type JudgedFinding,
  listedFingerprints,
  NEW_ISSUE_BRAKE,
  NEW_ISSUE_WINDOW_MS,
  REOPEN_WITHIN_MS,
  stateOfIssue,
} from "./fuzz-issue-classes";
import flood from "./fuzz-report-flood.fixtures.json";

const context = {
  runUrl: "https://github.com/stella/folio/actions/runs/42",
  sha: "abc123",
  source: "continuous fuzz",
  date: "2026-10-02T12:00:00Z",
  lane: "continuous-fuzz",
  trigger: RUN_TRIGGER.scheduled,
} satisfies Context;

const finding = (
  seed: number,
  message = "listLevel is 3, expected 2",
): Finding => {
  const error = new Error(message);
  const marker = failureMarker({
    test: "consumer flow lists / direct",
    seed,
    path: `0:${seed}`,
    repro: `PROPERTY_TEST_SEED=${seed} bun scripts/consumer-scenarios.ts`,
    failure: error,
  });
  const record = failureRecord(marker, error);
  return { record, seeds: [seed], records: [record] };
};

const FLOWS = ["insertText > save", "deleteBlock", "splitParagraph > undo"];
/** A failure of the same family as `finding`, with its own fingerprint per flow. */
const familyCase = (index: number): Finding => {
  const error = new Error("listLevel is 3, expected 2");
  const marker = failureMarker({
    test: "consumer flow lists / direct",
    seed: index,
    path: `0:${index}`,
    repro: `PROPERTY_TEST_SEED=${index} bun scripts/consumer-scenarios.ts`,
    failure: error,
    flow: FLOWS[index] ?? "",
  });
  const record = failureRecord(marker, error);
  return { record, seeds: [index], records: [record] };
};

/** Long before any run here: an issue that never counts against the brake. */
const OLD = "2026-01-01T00:00:00Z";

/** `now` is when the fake opens an issue: the clock of the run filing it. */
const fakeStore = (initial: Issue[] = [], now = () => context.date) => {
  const issues = initial.map((issue) => ({ ...issue }));
  const edits: number[] = [];
  const reopens: number[] = [];
  const comments: { number: number; comment: string }[] = [];
  const created: number[] = [];
  const requireIssue = (number: number) => {
    const issue = issues.find((candidate) => candidate.number === number);
    if (issue === undefined) throw new Error("Missing fake issue");
    return issue;
  };
  const store = {
    list: async () => issues.map((issue) => ({ ...issue })),
    create: async (title: string, body: string) => {
      const number = Math.max(0, ...issues.map((issue) => issue.number)) + 1;
      const issue = {
        number,
        title,
        body,
        createdAt: now(),
        state: "open",
        closedAt: null,
      } satisfies Issue;
      issues.push(issue);
      created.push(number);
      return { ...issue };
    },
    edit: async (number: number, body: string) => {
      requireIssue(number).body = body;
      edits.push(number);
    },
    reopen: async (number: number, comment: string) => {
      const issue = requireIssue(number);
      const { title, body, createdAt } = issue;
      issues[issues.indexOf(issue)] = {
        number,
        title,
        body,
        createdAt,
        state: "open",
        closedAt: null,
      };
      reopens.push(number);
      comments.push({ number, comment });
    },
  } satisfies IssueStore;
  return { store, issues, edits, reopens, comments, created };
};

const FIXED = { type: "fixed" } as const satisfies ClosedIssueDisposition;
const SUPERSEDED = {
  type: "superseded",
} as const satisfies ClosedIssueDisposition;

const report = (
  fake: ReturnType<typeof fakeStore>,
  findings: Finding[],
  runContext = context,
  awaiting?: (families: readonly AwaitingFamily[]) => void,
) =>
  fileClasses({
    findings,
    context: runContext,
    store: fake.store,
    known: new Map(),
    ...(awaiting && { awaiting }),
  });

const legacy = (closedAt: string | null = null): Issue => {
  const fields = {
    number: 20,
    title:
      "Fuzz failure [0123456789abcdef]: consumer flow lists / direct: listLevel is 3, expected 2",
    body: "Legacy failure details",
    createdAt: OLD,
  };
  return closedAt === null
    ? { ...fields, state: "open", closedAt }
    : { ...fields, state: "closed", closedAt, disposition: FIXED };
};

describe("where a finding stands", () => {
  const judge = async (
    fake: ReturnType<typeof fakeStore>,
    findings: Finding[],
    date = context.date,
  ) => {
    let judged: readonly JudgedFinding[] = [];
    await fileClasses({
      findings,
      context: { ...context, date, runUrl: `${context.runUrl}#${date}` },
      store: fake.store,
      known: new Map(),
      countsClean: false,
      judged: (standings) => {
        judged = standings;
      },
    });
    return judged.map(({ issue, standing, isListed }) => ({
      issue,
      standing,
      isListed,
    }));
  };

  test("one is known only while its issue is open", async () => {
    const fake = fakeStore();
    expect(await judge(fake, [familyCase(0)])).toEqual([
      { issue: "#1", standing: "opened", isListed: false },
    ]);
    expect(await judge(fake, [familyCase(0), familyCase(1)])).toEqual([
      { issue: "#1", standing: "open", isListed: true },
      { issue: "#1", standing: "open", isListed: false },
    ]);
    const [issue] = fake.issues;
    if (issue === undefined) throw new Error("Expected an issue");
    const closed = (disposition: ClosedIssueDisposition) =>
      fakeStore([
        { ...issue, state: "closed", closedAt: context.date, disposition },
      ]);
    expect(await judge(closed(SUPERSEDED), [familyCase(0)])).toEqual([
      { issue: "#1", standing: "closed", isListed: true },
    ]);
    expect(await judge(closed(FIXED), [familyCase(0)])).toEqual([
      { issue: "#1", standing: "reopened", isListed: true },
    ]);
    const later = new Date(
      Date.parse(context.date) + REOPEN_WITHIN_MS + 1,
    ).toISOString();
    expect(await judge(closed(FIXED), [familyCase(0)], later)).toEqual([
      { issue: "#2", standing: "opened", isListed: false },
    ]);
  });

  test("one past the brake waits for an issue", async () => {
    const recent = Array.from(
      { length: NEW_ISSUE_BRAKE },
      (_, index) =>
        ({
          number: index + 1,
          title: `Another family ${index}`,
          body: null,
          createdAt: context.date,
          state: "open",
          closedAt: null,
        }) satisfies Issue,
    );
    expect(await judge(fakeStore(recent), [familyCase(0)])).toMatchObject([
      { standing: "awaiting" },
    ]);
  });

  test("a failed lookup of the issues fails the run", async () => {
    const fake = fakeStore();
    fake.store.list = () => Promise.reject(new Error("No answer"));
    await expect(judge(fake, [familyCase(0)])).rejects.toThrow("No answer");
  });

  test("a run with a known finding is no clean run for any issue", async () => {
    const fake = fakeStore();
    await judge(fake, [familyCase(0)]);
    await judge(fake, [finding(1, "block texts differ")]);
    const before = fake.issues.map(({ body }) => body);
    expect(before).toHaveLength(2);
    await judge(fake, [familyCase(0)], "2026-10-03T12:00:00Z");
    expect(fake.issues.at(1)?.body).toBe(before.at(1) ?? "");
  });
});

describe("class issue filing", () => {
  test("pin coordinates reach the issue without replacing the replay path or adding raw values", async () => {
    const fake = fakeStore();
    const sample = finding(7);
    const read = (pin: unknown) =>
      parseFailureRecord({
        ...sample.record,
        marker: { ...sample.record.marker, path: "21:7", pin },
      });
    const pin = { path: "0:7", digest: "a32d6ff4" };
    const record = read({ ...pin, counterexample: "extra sample" });
    expect(read({ ...pin, path: "invalid" })?.marker.pin).toBeUndefined();
    expect(read({ ...pin, digest: "invalid" })?.marker.pin).toBeUndefined();
    if (!record) throw new Error("Missing property record");
    expect(record.marker.pin).toEqual(pin);
    await report(fake, [{ ...sample, record, records: [record] }]);
    const body = bodyOf(fake, 1);
    const seed = stateOfIssue({ number: 1, body })?.seeds.at(0);
    expect(seed?.path).toBe("21:7");
    expect(seed?.evidence).toContain(
      'Pin metadata: {"seed":7,"path":"0:7","digest":"a32d6ff4"}',
    );
    expect(body).not.toContain("extra sample");
  });
  test("renamed legacy class keys upgrade through the migration table", () => {
    expect(upgradeClassKey(["consumer-flow", "listLevel mismatch"])).toBe(
      '["consumer-invariant","numberingLevel"]',
    );
    expect(
      upgradeClassKey([
        "consumer-flow",
        "lists",
        "tracked-changes",
        "Missing numbering format for displayed label",
      ]),
    ).toBe('["consumer-invariant","numberingLabel"]');
  });
  test("same root cause retains every seed/path/replay and counts distinct runs", async () => {
    const fake = fakeStore();
    const first = finding(1);
    const second = finding(2, "listLevel is undefined, expected 4");
    // Another fixture and mode: another fingerprint, the same root cause.
    second.record.marker = failureMarker({
      ...second.record.marker,
      test: "consumer flow tables / tracked",
      failure: new Error("listLevel is 7, expected 4"),
    });
    expect(second.record.marker.cause?.signature).toBe(
      first.record.marker.cause?.signature,
    );
    expect(second.record.marker.fingerprint).not.toBe(
      first.record.marker.fingerprint,
    );
    second.record.replays.push("PROPERTY_TEST_SEED=2 bun scripts/replay.ts");
    await report(fake, [first, second]);
    expect(fake.created).toEqual([1]);
    const body = fake.issues.at(0)?.body;
    expect(body).toContain("Seen in 1 distinct runs; 2 replay rows.");
    expect(body).toContain(first.record.marker.fingerprint);
    expect(body).toContain(second.record.marker.fingerprint);
    expect(body).toContain("0:1");
    expect(body).toContain("0:2");
    expect(body).toContain("PROPERTY_TEST_SEED=2 bun scripts/replay.ts");
    await report(fake, [first, second]);
    expect(fake.edits).toEqual([]);
    await report(fake, [finding(3)]);
    expect(fake.edits).toEqual([1]);
    expect(fake.issues.at(0)?.body).toContain("Seen in 1 distinct runs");
    await report(fake, [first], {
      ...context,
      runUrl: "https://github.com/stella/folio/actions/runs/43",
    });
    expect(fake.issues.at(0)?.body).toContain("Seen in 2 distinct runs");
    expect(fake.created).toEqual([1]);
  });

  test("different classes create separate issues", async () => {
    const fake = fakeStore();
    await report(fake, [finding(1)]);
    const result = await report(fake, [
      finding(2),
      finding(3, "unrelated failure"),
    ]);
    expect(fake.created).toEqual([1, 2]);
    expect(fake.edits).toEqual([1]);
    expect(result.map(({ issue }) => issue)).toEqual(["#1", "#2"]);
    expect(fake.issues.map(({ title }) => title)).toEqual([
      "Consumer invariant: Numbering level is preserved",
      "Consumer flow: unrelated failure",
    ]);
    expect(fake.issues.at(0)?.body).toContain(
      `Root cause: \`${finding(1).record.marker.cause?.signature}\``,
    );
  });

  test("a family fixed under 14 days ago reopens with its new rows: the fix did not hold", async () => {
    expect(REOPEN_WITHIN_MS).toBe(14 * 24 * 60 * 60 * 1_000);
    const fake = fakeStore([legacy("2026-09-18T12:00:01Z")]);
    const result = await report(fake, [finding(1)]);
    expect(result.map(({ issue }) => issue)).toEqual(["#20"]);
    expect(fake.reopens).toEqual([20]);
    expect(fake.created).toEqual([]);
    expect(fake.issues.at(0)?.state).toBe("open");
    expect(fake.comments.at(0)?.comment).toContain(
      `Reopening: this family failed again in ${context.runUrl} after its fix closed it.`,
    );
    expect(fake.comments.at(0)?.comment).toContain(
      finding(1).record.marker.fingerprint,
    );
    expect(bodyOf(fake, 20)).toContain(
      `Regressed: this family failed again in ${context.runUrl} after its fix closed it; the fix did not hold it.`,
    );
    expect(rowCount(bodyOf(fake, 20))).toBe(1);
    // Open again, it takes later rows like any open family issue.
    await report(fake, [finding(2)], {
      ...context,
      runUrl: `${context.runUrl}0`,
    });
    expect(fake.reopens).toEqual([20]);
    expect(rowCount(bodyOf(fake, 20))).toBe(2);
  });

  test("a reopen records what the fix closed; what fails again needs new evidence", async () => {
    const fake = fakeStore();
    await report(fake, [familyCase(0), familyCase(1)]);
    const filed = fake.issues.at(0);
    if (filed === undefined) throw new Error("Missing filed issue");
    fake.issues[0] = {
      ...filed,
      state: "closed",
      closedAt: "2026-10-01T12:00:00Z",
      disposition: FIXED,
    };
    await report(fake, [familyCase(1), familyCase(2)], {
      ...context,
      runUrl: `${context.runUrl}0`,
    });
    expect(fake.reopens).toEqual([1]);
    const state = stateOfIssue({ number: 1, body: bodyOf(fake, 1) });
    if (state === null) throw new Error("Missing class state");
    const fingerprints = [0, 1, 2].map(
      (index) => familyCase(index).record.marker.fingerprint,
    );
    expect(new Set(fingerprints).size).toBe(3);
    // The fix closed the first two; the second failed again.
    expect(state.fixed).toEqual(fingerprints.slice(0, 1));
    expect(listedFingerprints(state).toSorted()).toEqual(
      fingerprints.toSorted(),
    );
  });

  test("a fixed fingerprint failing again on the reopened issue needs evidence again", async () => {
    const [a, b] = [familyCase(0), familyCase(1)];
    const fake = fakeStore();
    await report(fake, [a, b]);
    const filed = fake.issues.at(0);
    if (filed === undefined) throw new Error("Missing filed issue");
    fake.issues[0] = {
      ...filed,
      state: "closed",
      closedAt: "2026-10-01T12:00:00Z",
      disposition: FIXED,
    };
    const fixedAfter = (): string[] =>
      stateOfIssue({ number: 1, body: bodyOf(fake, 1) })?.fixed ?? [];
    // Run 1 reopens on A: only B is still fixed.
    await report(fake, [a], { ...context, runUrl: `${context.runUrl}1` });
    expect(fake.reopens).toEqual([1]);
    expect(fixedAfter()).toEqual([b.record.marker.fingerprint]);
    // Run 2 sees B fail on the open issue: nothing is fixed any more, so a
    // pull request with evidence for A alone cannot close it.
    await report(fake, [b], { ...context, runUrl: `${context.runUrl}2` });
    expect(fake.reopens).toEqual([1]);
    expect(fixedAfter()).toEqual([]);
    const state = stateOfIssue({ number: 1, body: bodyOf(fake, 1) });
    if (state === null) throw new Error("Missing class state");
    const evidenceForA: Evidence[] = [
      {
        kind: "flow",
        issue: 1,
        file: "test/consumer-scenarios/flows/a.json",
        title: `Guards #1 (${a.record.marker.fingerprint})`,
        digest: "0123abcd",
      },
    ];
    expect(uncoveredFingerprints(state, evidenceForA)).toEqual([
      b.record.marker.fingerprint,
    ]);
  });

  test("a run of a commit without the fix files to the fixed issue and leaves it closed", async () => {
    const closing = "c".repeat(40);
    const asked: [string, string][] = [];
    const file = async (ancestry: Ancestry) => {
      const fake = fakeStore([legacy("2026-10-01T12:00:00Z")]);
      const result = await fileClasses({
        findings: [finding(1)],
        context,
        store: { ...fake.store, closingCommit: async () => closing },
        known: new Map(),
        isAncestor: async (ancestor, descendant) => {
          asked.push([ancestor, descendant]);
          return ancestry;
        },
      });
      return { fake, result };
    };
    const before = await file("not-ancestor");
    expect(before.result.map(({ issue }) => issue)).toEqual(["#20"]);
    expect(before.fake.reopens).toEqual([]);
    expect(before.fake.created).toEqual([]);
    expect(before.fake.edits).toEqual([]);
    expect(asked).toEqual([[closing, context.sha]]);
    // With the fix in its history, or no way to tell, the failure recurred.
    for (const ancestry of ["ancestor", "unknown"] as const) {
      // oxlint-disable-next-line no-await-in-loop -- one case at a time
      const after = await file(ancestry);
      expect(after.fake.reopens).toEqual([20]);
    }
  });

  test("a family fixed 14 or more days ago opens one new linked issue, and later runs add rows to it", async () => {
    const fake = fakeStore();
    await report(fake, [finding(1)]);
    const filed = fake.issues.at(0);
    if (filed === undefined) throw new Error("Missing filed issue");
    fake.issues[0] = {
      ...filed,
      state: "closed",
      closedAt: "2026-09-01T12:00:00Z",
      disposition: FIXED,
    };
    const later = { ...context, runUrl: `${context.runUrl}0` };
    await report(fake, [finding(1), finding(2)], later);
    expect(fake.reopens).toEqual([]);
    expect(fake.created).toEqual([1, 2]);
    expect(fake.issues.at(0)?.state).toBe("closed");
    expect(bodyOf(fake, 2)).toContain("Previous occurrence: #1.");
    expect(rowCount(bodyOf(fake, 2))).toBe(2);
    await report(fake, [finding(3)], {
      ...context,
      runUrl: `${context.runUrl}1`,
    });
    expect(fake.created).toEqual([1, 2]);
    expect(rowCount(bodyOf(fake, 2))).toBe(3);
    expect(bodyOf(fake, 2)).toContain("Previous occurrence: #1.");
  });

  test("a fixed family reopens for another root cause of it too", async () => {
    const fake = fakeStore();
    await report(fake, [finding(1)]);
    const filed = fake.issues.at(0);
    if (filed === undefined) throw new Error("Missing filed issue");
    fake.issues[0] = {
      ...filed,
      state: "closed",
      closedAt: "2026-10-01T12:00:00Z",
      disposition: FIXED,
    };
    const other = finding(2);
    other.record.marker = failureMarker({
      ...other.record.marker,
      flow: "insertText > save",
      failure: new Error("listLevel is 7, expected 4"),
    });
    await report(fake, [other]);
    // The fix had to hold the family, not only the root cause it pinned.
    expect(fake.reopens).toEqual([1]);
    expect(fake.created).toEqual([1]);
    expect(rowCount(bodyOf(fake, 1))).toBe(2);
    expect(bodyOf(fake, 1)).toContain("Regressed: this family failed again");
  });

  const namedFinding = (
    name: string,
    seed: number,
    counterexample?: unknown,
  ) => {
    const failure = new Error("[invariant:x.law] A law\n.a: 1 → 2");
    const marker = failureMarker({
      test: name,
      seed,
      repro: `PROPERTY_TEST_SEED=${seed} bun test`,
      failure,
      ...(counterexample === undefined ? {} : { counterexample }),
    });
    const record = failureRecord(marker, failure);
    return { record, seeds: [seed], records: [record] };
  };

  test("two signatures in one family give one issue with two rows", async () => {
    const name = "packages/core/src/a.property.test.ts::one";
    const first = namedFinding(name, 1, {
      operations: [{ type: "insertText" }],
    });
    const second = namedFinding(name, 2, {
      operations: [{ type: "deleteBlock" }],
    });
    expect(first.record.marker.cause?.signature).not.toBe(
      second.record.marker.cause?.signature,
    );
    const fake = fakeStore();
    const result = await report(fake, [first]);
    await report(fake, [second], {
      ...context,
      runUrl: `${context.runUrl}0`,
    });
    expect(fake.created).toEqual([1]);
    expect(new Set(result.map(({ issue }) => issue))).toEqual(new Set(["#1"]));
    const body = bodyOf(fake, 1);
    expect(rowCount(body)).toBe(2);
    expect(body).toContain(
      `Root causes tracked here: \`${first.record.marker.cause?.signature}\`, \`${second.record.marker.cause?.signature}\``,
    );
  });

  test("an open root-cause bucket takes every new signature of its family", async () => {
    const name = "packages/core/src/a.property.test.ts::one";
    const first = namedFinding(name, 1, {
      operations: [{ type: "insertText" }],
    });
    const family = failureClass(name, first.record.marker.assertion);
    const bucketKey = escaped(
      JSON.stringify(["root-cause", "0123456789abcdef"]),
    );
    const bucket = (number: number) =>
      openIssue(
        number,
        `${family.title} [01234567]`,
        `<!-- fuzz-class: ${bucketKey} -->\n<!-- fuzz-class-state ${escaped(
          JSON.stringify({
            key: JSON.stringify(["root-cause", "0123456789abcdef"]),
            runs: [],
            seeds: [],
            symptom: family.key,
          }),
        )} -->`,
      );
    const fake = fakeStore([bucket(40), bucket(41)]);
    const result = await report(fake, [first]);
    expect(fake.created).toEqual([]);
    expect(fake.edits).toEqual([40]);
    expect(result.map(({ issue }) => issue)).toEqual(["#40"]);
    expect(familyOfIssue(bucket(40))).toBe(family.key);
  });

  test("two root causes behind one fingerprint are both tracked", async () => {
    const name = "packages/core/src/a.property.test.ts::one";
    const first = namedFinding(name, 1, {
      operations: [{ type: "insertText" }],
    });
    const second = namedFinding(name, 2, {
      operations: [{ type: "deleteBlock" }],
    });
    expect(first.record.marker.fingerprint).toBe(
      second.record.marker.fingerprint,
    );
    const key = failureClass(name, first.record.marker.assertion).key;
    const fake = fakeStore([
      {
        number: 31,
        title: "An open issue of this symptom class",
        body: `<!-- fuzz-class: ${key} -->`,
        createdAt: OLD,
        state: "open",
        closedAt: null,
      },
    ]);
    await report(fake, [
      {
        record: first.record,
        seeds: [1, 2],
        records: [first.record, second.record],
      },
    ]);
    const state = JSON.parse(
      /<!-- fuzz-class-state (\{[^\n]*\}) -->/u.exec(bodyOf(fake, 31))?.[1] ??
        "{}",
    ) as { causes: string[] };
    expect(state.causes.toSorted()).toEqual(
      [
        first.record.marker.cause?.signature ?? "",
        second.record.marker.cause?.signature ?? "",
      ].toSorted(),
    );
  });

  for (const closedAt of ["2026-09-18T12:00:00Z", "2026-09-17T12:00:00Z"]) {
    test(`a class fixed at least 14 days ago opens a linked issue (${closedAt})`, async () => {
      const fake = fakeStore([legacy(closedAt)]);
      await report(fake, [finding(1)]);
      expect(fake.reopens).toEqual([]);
      expect(fake.created).toEqual([21]);
      expect(fake.issues.at(1)?.body).toContain("Previous occurrence: #20");
    });
  }

  test("any open legacy issue beats a closed marker issue; lowest open wins", async () => {
    const signature = failureClass(
      "consumer flow lists / direct",
      "listLevel is 3, expected 2",
    );
    const marker = `<!-- fuzz-class: ${signature.key} -->`;
    const fake = fakeStore([
      { ...legacy(context.date), number: 19, body: marker },
      { ...legacy(), number: 21 },
      legacy(),
      { ...legacy(), number: 22, body: marker },
    ]);
    const result = await report(fake, [finding(1)]);
    expect(result.map(({ issue }) => issue)).toEqual(["#20"]);
    expect(fake.edits).toEqual([20]);
    expect(fake.reopens).toEqual([]);
    expect(fake.created).toEqual([]);
  });

  test("latest closed occurrence is selected by closure time", async () => {
    const recent = fakeStore([
      { ...legacy("2026-10-01T12:00:00Z"), number: 19 },
      legacy("2026-09-01T12:00:00Z"),
    ]);
    const reopened = await report(recent, [finding(1)]);
    expect(reopened.at(0)?.issue).toBe("#19");
    expect(recent.reopens).toEqual([19]);
    const old = fakeStore([
      { ...legacy("2026-09-02T12:00:00Z"), number: 19 },
      legacy("2026-09-01T12:00:00Z"),
    ]);
    const result = await report(old, [finding(1)]);
    expect(result.at(0)?.issue).toBe("#21");
    expect(old.reopens).toEqual([]);
    expect(bodyOf(old, 21)).toContain("Previous occurrence: #19");
  });

  test("known fingerprint and primary registry entries do not create issues", async () => {
    const fake = fakeStore();
    const known = finding(1);
    const result = await fileClasses({
      findings: [known],
      context,
      store: fake.store,
      known: new Map([[known.record.marker.fingerprint, "#100"]]),
    });
    expect(result.at(0)?.issue).toBe("#100");
    expect(fake.created).toEqual([]);
    known.record.marker.primary = "0123456789abcdef";
    const primary = await fileClasses({
      findings: [known],
      context,
      store: fake.store,
      known: new Map([["0123456789abcdef", "#101"]]),
    });
    expect(primary.at(0)?.issue).toBe("#101");
  });

  test("human legacy finding matches exact fingerprint without collapsing unrelated generic failures", async () => {
    const first = finding(1, "expect(received).toEqual(expected)");
    const human = {
      ...legacy(),
      title:
        "Revision acceptance: accepted tracked batches differ from direct batches",
      body: `Historical trace\n<!-- fuzz-failure-state ${JSON.stringify({ fingerprint: first.record.marker.fingerprint, primary: "0123456789abcdef" })} -->`,
    };
    const fake = fakeStore([human]);
    const result = await report(fake, [
      first,
      finding(2, "expect(received).toEqual(expected) with something different"),
    ]);
    expect(result.at(0)?.issue).toBe("#20");
    expect(result.at(1)?.issue).toBe("#21");
    expect(fake.issues.at(0)?.body).toContain("Historical trace");
    expect(fake.issues.at(0)?.body).toContain("| lists |  | direct |");
    await report(fake, [first]);
    expect(fake.edits).toEqual([20]);
  });

  test("one record known to a legacy issue takes the whole class there", async () => {
    for (const reverse of [false, true]) {
      const first = finding(1, "expect(received).toEqual(expected)");
      const second = finding(2, "expect(received).toEqual(expected)");
      expect(second.record.marker.fingerprint).toBe(
        first.record.marker.fingerprint,
      );
      first.record.marker.primary = "0123456789abcdef";
      const human = {
        ...legacy(),
        title:
          "Revision acceptance: accepted tracked batches differ from direct batches",
        body: '<!-- fuzz-failure-state {"fingerprint":"0123456789abcdef"} -->',
      };
      const fake = fakeStore([human]);
      const records = [first.record, second.record];
      const combined = {
        record: first.record,
        seeds: [1, 2],
        records: reverse ? records.toReversed() : records,
      } satisfies Finding;
      const result = await report(fake, [combined]);
      expect(result).toEqual([
        { fingerprint: first.record.marker.fingerprint, issue: "#20" },
      ]);
      expect(fake.created).toEqual([]);
      expect(fake.edits).toEqual([20]);
      expect(fake.issues.at(0)?.body).toContain("2 replay rows");
    }
  });

  test("a legacy fingerprint never pulls an issue away from the class it is marked with", async () => {
    const item = finding(1, "unrelated failure");
    const other = failureClass(
      "consumer flow lists / direct",
      "listLevel is 3, expected 2",
    );
    const marked = {
      ...legacy(),
      body: `<!-- fuzz-class: ${other.key} -->\n<!-- fuzz-failure-state ${JSON.stringify({ fingerprint: item.record.marker.fingerprint })} -->`,
    };
    const fake = fakeStore([marked]);
    await report(fake, [item]);
    expect(fake.edits).toEqual([]);
    expect(fake.created).toEqual([21]);
  });

  test("replay text cannot terminate hidden state and split an idempotent class", async () => {
    const fake = fakeStore();
    const item = finding(1);
    item.record.replays = ["bun replay.ts --text '<!-- hidden -->'"];
    item.record.error = "literal --> in assertion";
    await report(fake, [item]);
    await report(fake, [item]);
    expect(fake.created).toEqual([1]);
    expect(fake.edits).toEqual([]);
    expect(fake.issues.at(0)?.body).toContain("\\u003e");
  });

  test("legacy terminal colors round-trip only inside evidence", async () => {
    const fake = fakeStore();
    const item = finding(7);
    item.record.error =
      'quoted "log"\n\\^[[2m dim\\^[[22m\n\\^[[1;32m green\\^[[0m';
    await report(fake, [item, finding(8)]);
    const body = bodyOf(fake, 1);
    const read = (text: string) => stateOfIssue({ number: 1, body: text });
    const expected = read(body);
    expect(expected?.seeds.at(0)?.evidence).toContain(item.record.error);
    const archived = body.replaceAll("\\\\^[[", "\\^[[");
    expect(archived).not.toBe(body);
    expect(read(archived)).toEqual(expected);
    for (const field of ["repro", "flow", "firstSeenRun"]) {
      const prefix = '"' + field + '":"';
      const damaged = archived.replace(prefix, prefix + "\\^[[2m");
      expect(() => read(damaged)).toThrow("not JSON");
    }
    for (const invalid of ["\\q", "\\^[[22K", "\\^[[x", "\\^[[2"]) {
      expect(() => read(archived.replaceAll("\\^[[22m", invalid))).toThrow(
        "not JSON",
      );
    }
  });

  test("a malformed class state fails the run instead of being rebuilt or opening a duplicate", async () => {
    const signature = failureClass(
      "consumer flow lists / direct",
      "listLevel is 3, expected 2",
    );
    const marker = `<!-- fuzz-class: ${signature.key} -->`;
    for (const state of [
      `{"key":${JSON.stringify(signature.key)},"runs":[],"seeds":[{"seed":"bad"}]}`,
      `{"key":${JSON.stringify(signature.key)},"runs":[`,
      `{"key":"[\\"consumer-flow\\",\\"other\\"]","runs":[],"seeds":[]}`,
    ]) {
      const body = `${marker}\n<!-- fuzz-class-state ${state} -->`;
      for (const issueState of ["open", "closed"] as const) {
        const issue: Issue =
          issueState === "open"
            ? { ...legacy(), body }
            : { ...legacy(context.date), body };
        const fake = fakeStore([issue]);
        // oxlint-disable-next-line no-await-in-loop -- one case at a time
        await expect(report(fake, [finding(1)])).rejects.toThrow(
          "Issue #20 has a malformed fuzz-class-state",
        );
        expect(writes(fake)).toBe(0);
        expect(fake.issues.at(0)?.body).toBe(body);
      }
    }
  });
});

const failing = (
  failure: { test: string; message: string },
  seed: number,
): Finding => {
  const error = new Error(failure.message);
  const marker = failureMarker({
    test: failure.test,
    seed,
    repro: `FOLIO_SCENARIO_SEED=${seed} bun scripts/consumer-scenarios.ts`,
    failure: error,
  });
  const record = failureRecord(marker, error);
  return { record, seeds: [seed], records: [record] };
};

const floodFindings = (): Finding[] =>
  flood.failures.map((failure, index) => failing(failure, 1_000 + index));

const escaped = (json: string): string =>
  json.replaceAll("<", "\\u003c").replaceAll(">", "\\u003e");

/** The class marker as it was written while the key held the fixture and the mode. */
const oldMarker = (signature: readonly string[]): string =>
  `<!-- fuzz-class: ${escaped(JSON.stringify(signature))} -->`;

const openIssue = (
  number: number,
  title: string,
  body = "Legacy failure details",
): Issue => ({
  number,
  title,
  body,
  createdAt: OLD,
  state: "open",
  closedAt: null,
});

const standingIssues = (): Issue[] =>
  flood.standing.map(({ number, title }) => openIssue(number, title));

const writes = (fake: ReturnType<typeof fakeStore>): number =>
  fake.created.length + fake.edits.length + fake.reopens.length;

const bodyOf = (fake: ReturnType<typeof fakeStore>, number: number): string =>
  fake.issues.find((issue) => issue.number === number)?.body ?? "";

const rowCount = (body: string): number =>
  body.split("\n").filter((line) => /^\| [0-9a-f]{16} \|/u.test(line)).length;

const snapshot = (fake: ReturnType<typeof fakeStore>): string =>
  JSON.stringify(fake.issues);

const NUMBERING = "Consumer flow: Numbering provenance missing for <id>";
const REPACK = "Consumer flow: Cannot repack invalid DOCX document model";
const EQUALITY = "expect(received).toEqual(expected)";

describe("a failure seen across fixtures and modes", () => {
  test("the recorded signatures collapse into invariant classes", () => {
    const findings = floodFindings();
    expect(findings).toHaveLength(18);
    expect(
      new Set(findings.map(({ record }) => record.marker.fingerprint)).size,
    ).toBe(18);
    const classes = new Set(
      findings.map(
        ({ record: { marker } }) =>
          failureClass(marker.test, marker.assertion).key,
      ),
    );
    expect(classes.size).toBeLessThan(18);
    expect(classes).toContain('["consumer-invariant","numberingKind"]');
  });

  test("files one issue per failure and adds rows to the open issues it already has", async () => {
    const fake = fakeStore(standingIssues());
    const result = await report(fake, floodFindings());

    const opened = fake.issues.filter(({ number }) =>
      fake.created.includes(number),
    );
    expect(opened.map(({ title }) => title).toSorted()).toEqual([
      REPACK,
      NUMBERING,
      `Fuzz checks: accepting every revision matches the direct edit: ${EQUALITY}`,
      `Fuzz checks: numbering survives save and reopen: ${EQUALITY}`,
      `Fuzz checks: round-trip preserves document structure: ${EQUALITY}`,
    ]);
    expect(fake.issues).toHaveLength(8);
    expect(fake.edits.toSorted()).toEqual([1384, 1389, 1409]);
    expect(fake.reopens).toEqual([]);

    // The fixtures and modes of a class are the rows of its one issue.
    expect(rowCount(bodyOf(fake, 1384))).toBe(6);
    expect(rowCount(bodyOf(fake, 1389))).toBe(2);
    expect(rowCount(bodyOf(fake, 1409))).toBe(1);
    for (const number of [1384, 1389, 1409]) {
      expect(bodyOf(fake, number)).toContain("Legacy failure details");
    }
    expect(bodyOf(fake, 1389)).toContain("| lists |  | suggested |");
    expect(bodyOf(fake, 1389)).toContain("| styleNumbered |  | direct |");
    const numbering =
      opened.find(({ title }) => title === NUMBERING)?.body ?? "";
    expect(rowCount(numbering)).toBe(5);
    for (const cells of [
      "| comments |  | tracked-changes |",
      "| plain |  | tracked-changes |",
      "| emoji |  | tracked-changes |",
      "| stories |  | tracked-changes |",
      "| tables |  | suggested |",
    ]) {
      expect(numbering).toContain(cells);
    }
    for (const { body } of opened.filter(({ title }) => title !== NUMBERING)) {
      expect(rowCount(body ?? "")).toBe(1);
    }

    // Every finding went to exactly one issue.
    expect(result).toHaveLength(18);
    expect(new Set(result.map(({ fingerprint }) => fingerprint)).size).toBe(18);
    expect(new Set(result.map(({ issue }) => issue)).size).toBe(8);

    const after = snapshot(fake);
    const written = writes(fake);
    await report(fake, floodFindings());
    expect(writes(fake)).toBe(written);
    expect(snapshot(fake)).toBe(after);
  });

  test("open issues that are now one class are left open; only the lowest takes rows", async () => {
    const earlierRun = "https://github.com/stella/folio/actions/runs/41";
    const earlierState = (signature: readonly string[]): string =>
      `<!-- fuzz-class-state ${escaped(
        JSON.stringify({
          key: JSON.stringify(signature),
          runs: [earlierRun],
          seeds: [
            {
              fingerprint: "a1904c0b553b8545",
              flow: "deleteBlock > setBlockParagraphProperties",
              mode: "tracked-changes",
              seed: 1_026_398_003,
              path: null,
              repro: "replay",
              replays: ["replay"],
              evidence: "collisions flow failed at step 14",
              firstSeenRun: earlierRun,
            },
          ],
        }),
      )} -->`;
    const fake = fakeStore([
      ...standingIssues(),
      ...flood.filed.map(({ number, title, signature }) =>
        openIssue(
          number,
          title,
          number === 1453
            ? `${oldMarker(signature)}\n${earlierState(signature)}`
            : oldMarker(signature),
        ),
      ),
    ]);
    const before = new Map(
      fake.issues.map(({ number, body }) => [number, body]),
    );
    const result = await report(fake, floodFindings());

    expect(fake.created).toEqual([]);
    expect(fake.reopens).toEqual([]);
    const canonical = [1384, 1389, 1409, 1448, 1449, 1450, 1453, 1466];
    expect(fake.edits.toSorted()).toEqual(canonical);
    expect(fake.issues).toHaveLength(21);
    for (const issue of fake.issues) {
      expect(issue.state).toBe("open");
      if (!canonical.includes(issue.number)) {
        expect(before.has(issue.number)).toBe(true);
        expect(issue.body).toBe(before.get(issue.number) ?? null);
      }
    }
    expect(new Set(result.map(({ issue }) => issue))).toEqual(
      new Set(canonical.map((number) => `#${number}`)),
    );
    expect(rowCount(bodyOf(fake, 1384))).toBe(6);
    // Rows an issue already had under the earlier key are kept, not set aside.
    expect(bodyOf(fake, 1453)).toContain(
      "Seen in 2 distinct runs; 6 replay rows.",
    );
    expect(bodyOf(fake, 1453)).toContain("| a1904c0b553b8545 |");
    expect(bodyOf(fake, 1453)).not.toContain("Legacy report");

    const after = snapshot(fake);
    await report(fake, floodFindings());
    expect(fake.edits.toSorted()).toEqual(canonical);
    expect(fake.created).toEqual([]);
    expect(snapshot(fake)).toBe(after);
  });
});

describe("a family issue closed without a fix", () => {
  const numberingFinding = (): Finding => {
    const failure = flood.failures.at(0);
    if (failure === undefined) throw new Error("Missing fixture");
    return failing(failure, 7);
  };
  const signature = [
    "consumer-flow",
    "plain",
    "tracked-changes",
    "Numbering provenance missing for <id>",
  ];
  const duplicate = (overrides: Partial<ClosedIssue> = {}): ClosedIssue => ({
    number: 1454,
    title: NUMBERING,
    body: oldMarker(signature),
    state: "closed",
    closedAt: "2026-10-02T09:00:00Z",
    createdAt: OLD,
    disposition: SUPERSEDED,
    ...overrides,
  });
  const target = (body = "Human notes"): Issue =>
    openIssue(1300, "Paragraph numbering is lost after a delete", body);

  const GENERIC_FAILURE = {
    test: "browser input preserves readers",
    message: "expect(received).toEqual(expected) // deep equality",
  };
  const closedClassIssue = async (findings: Finding[]) => {
    const created = fakeStore([]);
    await report(created, findings);
    const issue = created.issues.at(0);
    if (issue === undefined) throw new Error("Missing issue");
    return {
      number: issue.number,
      title: issue.title,
      body: issue.body,
      createdAt: issue.createdAt,
      state: "closed",
      closedAt: "2026-10-02T09:00:00Z",
      disposition: SUPERSEDED,
    } satisfies ClosedIssue;
  };

  test("a new failure of a class closed without a fix gets its own open issue", async () => {
    const dispositions = [SUPERSEDED, { type: "duplicate" }] as const;
    for (const disposition of dispositions) {
      for (const closedAt of ["2026-10-02T09:00:00Z", "2026-01-01T00:00:00Z"]) {
        const fake = fakeStore([
          target(),
          duplicate({ disposition, closedAt }),
        ]);
        const result = await report(fake, [numberingFinding()]);
        const opened = fake.created.at(0);
        if (opened === undefined) throw new Error("Nothing was opened");
        expect(result.map(({ issue }) => issue)).toEqual([`#${opened}`]);
        expect(fake.reopens).toEqual([]);
        expect(fake.edits).toEqual([]);
        expect(fake.issues.find(({ number }) => number === 1454)?.state).toBe(
          "closed",
        );
        expect(bodyOf(fake, 1454)).toBe(oldMarker(signature));
        expect(bodyOf(fake, opened)).toContain("Previous occurrence: #1454.");
        expect(rowCount(bodyOf(fake, opened))).toBe(1);
        expect(bodyOf(fake, 1300)).toBe("Human notes");
        // The open issue carries the family from here on.
        await report(fake, [numberingFinding()]);
        expect(fake.created).toEqual([opened]);
      }
    }
  });

  test("the failure a closure listed stays closed and writes nothing", async () => {
    const listed = failing(GENERIC_FAILURE, 7);
    const closed = await closedClassIssue([listed]);
    const fake = fakeStore([closed]);
    const result = await report(fake, [failing(GENERIC_FAILURE, 7)]);
    expect(result.map(({ issue }) => issue)).toEqual([`#${closed.number}`]);
    expect(writes(fake)).toBe(0);
    expect(fake.reopens).toEqual([]);
  });

  test("a closed class issue does not take a different failure that shares its key", async () => {
    const flowed = (flow: string, seed: number) => {
      const failure = new Error(GENERIC_FAILURE.message);
      const record = failureRecord(
        failureMarker({
          test: GENERIC_FAILURE.test,
          seed,
          repro: `FOLIO_FUZZ_SEEDS=${seed} bunx playwright test`,
          failure,
          flow,
        }),
        failure,
      );
      return { record, seeds: [seed], records: [record] } satisfies Finding;
    };
    const known = flowed("tables: dragCellDelete → typing", 29);
    const closed = await closedClassIssue([known]);
    const fake = fakeStore([closed]);
    const unrelated = flowed("tables: imeReplacement → enter", 83);
    expect(unrelated.record.marker.primary).toBe(known.record.marker.primary);
    await report(fake, [unrelated]);
    expect(fake.created).toHaveLength(1);
    expect(fake.reopens).toEqual([]);
    expect(fake.edits).toEqual([]);
    const opened = fake.created.at(0);
    if (opened === undefined) throw new Error("Nothing was opened");
    expect(bodyOf(fake, opened)).toContain(unrelated.record.marker.fingerprint);
    expect(bodyOf(fake, opened)).not.toContain(known.record.marker.fingerprint);
  });

  test("a closed issue predating class markers covers its fingerprint, not its primary", async () => {
    const flowed = (flow: string) => {
      const failure = new Error(GENERIC_FAILURE.message);
      const record = failureRecord(
        failureMarker({
          test: GENERIC_FAILURE.test,
          seed: 29,
          repro: "FOLIO_FUZZ_SEEDS=29 bunx playwright test",
          failure,
          flow,
        }),
        failure,
      );
      return { record, seeds: [29], records: [record] } satisfies Finding;
    };
    const known = flowed("tables: dragCellDelete → typing");
    const legacyBody = `Notes\n<!-- fuzz-failure-state ${JSON.stringify({
      fingerprint: known.record.marker.fingerprint,
      primary: known.record.marker.primary,
    })} -->`;
    const closed: ClosedIssue = {
      number: 1341,
      title: "Table input: accepted text differs",
      body: legacyBody,
      createdAt: OLD,
      state: "closed",
      closedAt: "2026-10-02T09:00:00Z",
      disposition: SUPERSEDED,
    };
    const same = fakeStore([closed]);
    await report(same, [known]);
    expect(writes(same)).toBe(0);
    const other = fakeStore([closed]);
    await report(other, [flowed("tables: imeReplacement → enter")]);
    expect(other.created).toHaveLength(1);
    expect(bodyOf(other, 1341)).toBe(legacyBody);
    expect(other.reopens).toEqual([]);
  });

  test("rows appended to a closed issue under the old policy decide nothing", async () => {
    const listed = failing(GENERIC_FAILURE, 7);
    const clean = await closedClassIssue([listed]);
    const closed = {
      ...clean,
      body: `Closed without a fix; recurrences are recorded here and do not reopen it.\n${clean.body}`,
    };
    const fake = fakeStore([closed]);
    await report(fake, [failing(GENERIC_FAILURE, 7)]);
    expect(fake.created).toHaveLength(1);
    expect(fake.reopens).toEqual([]);
    expect(bodyOf(fake, closed.number)).toBe(closed.body);
  });

  test("a fixed closure reopens within 14 days and opens a new linked issue after", async () => {
    const recent = fakeStore([target(), duplicate({ disposition: FIXED })]);
    const reopened = await report(recent, [numberingFinding()]);
    expect(reopened.map(({ issue }) => issue)).toEqual(["#1454"]);
    expect(recent.reopens).toEqual([1454]);
    expect(recent.created).toEqual([]);
    expect(bodyOf(recent, 1300)).toBe("Human notes");
    const old = fakeStore([
      target(),
      duplicate({ disposition: FIXED, closedAt: "2026-09-18T12:00:00Z" }),
    ]);
    const result = await report(old, [numberingFinding()]);
    expect(result.map(({ issue }) => issue)).toEqual(["#1455"]);
    expect(old.reopens).toEqual([]);
    expect(old.created).toEqual([1455]);
    expect(bodyOf(old, 1455)).toContain("Previous occurrence: #1454");
  });
});

describe("a long-lived class", () => {
  const longFinding = (seed: number): Finding => {
    const found = finding(seed);
    const flow = JSON.stringify({ seed, steps: "s".repeat(6_000) });
    const repro = `bun scripts/consumer-scenarios.ts --seed ${String(seed)} --flow '${flow}'`;
    found.record.marker = { ...found.record.marker, repro };
    found.record.replays = [repro, `${repro} --again`];
    found.record.error = `${found.record.error}\n${"e".repeat(4_000)}`;
    return found;
  };

  test("keeps a body GitHub accepts and its newest rows as runs add seeds", async () => {
    const fake = fakeStore();
    for (let run = 1; run <= 30; run += 1) {
      // oxlint-disable-next-line no-await-in-loop -- runs report one after the other
      await report(fake, [longFinding(run)], {
        ...context,
        runUrl: `https://github.com/stella/folio/actions/runs/${String(run)}`,
      });
      const body = fake.issues.at(0)?.body ?? "";
      expect(body.length).toBeLessThanOrEqual(CLASS_BODY_LIMIT);
      expect(body).toContain(`--seed ${String(run)} `);
    }
    expect(fake.created).toEqual([1]);
    const body = fake.issues.at(0)?.body ?? "";
    expect(body).toContain("Seen in 30 distinct runs");
    expect(body).not.toContain("--seed 1 ");
    // A report of an already listed seed still finds the one open issue.
    await report(fake, [longFinding(30)], {
      ...context,
      runUrl: "https://github.com/stella/folio/actions/runs/31",
    });
    expect(fake.created).toEqual([1]);
  });
});

describe("the brake on new issues", () => {
  const NAMES = [
    "alpha",
    "bravo",
    "charlie",
    "delta",
    "echo",
    "foxtrot",
    "golf",
    "hotel",
    "india",
    "juliett",
    "kilo",
    "lima",
  ];
  const fresh = (count: number, from = 0): Finding[] =>
    NAMES.slice(from, from + count).map((name, index) =>
      failing(
        {
          test: "consumer flow plain / direct",
          message: `unexpected ${name} state`,
        },
        from + index,
      ),
    );
  const standing = (): Issue[] =>
    standingIssues().filter(({ number }) => number === 1389);
  const comment = (): Finding =>
    failing(
      { test: "consumer flow tables / direct", message: "no comment" },
      99,
    );
  const HOUR_MS = 60 * 60 * 1_000;
  const at = (hours: number): string =>
    new Date(Date.parse(context.date) + hours * HOUR_MS).toISOString();
  const runAt = (hours: number, lane = context.lane) => ({
    ...context,
    runUrl: `https://github.com/stella/folio/actions/runs/${String(1_000 + hours)}`,
    date: at(hours),
    lane,
  });
  const awaitingIssues = (fake: ReturnType<typeof fakeStore>) =>
    fake.issues.filter(isAwaitingIssue);
  /** Every family of `findings` has an open issue or a row on the standing one. */
  const expectVisible = (
    fake: ReturnType<typeof fakeStore>,
    findings: readonly Finding[],
  ) => {
    const open = new Set(
      fake.issues
        .filter((issue) => issue.state === "open" && !isAwaitingIssue(issue))
        .map(familyOfIssue),
    );
    const listed = awaitingIssues(fake)
      .filter(({ state }) => state === "open")
      .map(({ body }) => body ?? "")
      .join("\n");
    for (const { record } of findings) {
      const { key } = failureClass(record.marker.test, record.marker.assertion);
      if (!open.has(key)) expect(listed).toContain(record.marker.fingerprint);
    }
  };

  test("families past it are rows of one standing issue and the run summary; none goes unfiled", async () => {
    expect(NEW_ISSUE_BRAKE).toBe(10);
    let clock = context.date;
    const fake = fakeStore(standing(), () => clock);
    const told: string[][] = [];
    const summary = (families: readonly AwaitingFamily[]) =>
      told.push(families.map(({ title }) => title));
    const findings = [...fresh(12), comment()];
    const result = await report(fake, findings, context, summary);
    const [awaiting, ...others] = awaitingIssues(fake);
    if (awaiting === undefined) throw new Error("No standing issue");
    expect(others).toEqual([]);
    expect(awaiting.title).toBe(AWAITING_TITLE);
    expect(fake.created).toHaveLength(NEW_ISSUE_BRAKE + 1);
    expect(fake.edits).toEqual([1389]);
    // The families seen most open first; ties go by key, so the last two wait.
    expect(told).toEqual([
      [
        "Consumer flow: unexpected kilo state",
        "Consumer flow: unexpected lima state",
      ],
    ]);
    for (const name of ["kilo", "lima"])
      expect(awaiting.body).toContain(`unexpected ${name} state`);
    expect(result).toHaveLength(13);
    expect(
      result
        .filter(({ issue }) => issue === `#${awaiting.number}`)
        .map(({ fingerprint }) => fingerprint),
    ).toEqual(fresh(2, 10).map(({ record }) => record.marker.fingerprint));
    expectVisible(fake, findings);

    // Within the day nothing more opens; the standing issue is reused.
    clock = at(23);
    await report(fake, fresh(12), runAt(23), summary);
    expect(fake.created).toHaveLength(NEW_ISSUE_BRAKE + 1);
    expect(awaitingIssues(fake)).toHaveLength(1);
    expect(told).toHaveLength(2);
    expectVisible(fake, findings);

    // A day on, the waiting families get their issues and leave the list.
    clock = at(25);
    const next = await report(fake, fresh(12), runAt(25), summary);
    expect(fake.created).toHaveLength(NEW_ISSUE_BRAKE + 3);
    expect(told).toHaveLength(2);
    expect(next.map(({ issue }) => issue)).not.toContain(`#${awaiting.number}`);
    expect(bodyOf(fake, awaiting.number)).toContain("No family is waiting.");
    expect(
      new Set(
        fake.issues
          .filter((issue) => !isAwaitingIssue(issue))
          .map(familyOfIssue),
      ).size,
    ).toBe(13);
  });

  test("a closed standing issue reopens when families wait again", async () => {
    const fake = fakeStore();
    await report(fake, fresh(12));
    const awaiting = awaitingIssues(fake).at(0);
    if (awaiting === undefined) throw new Error("No standing issue");
    const index = fake.issues.indexOf(awaiting);
    fake.issues[index] = {
      ...awaiting,
      state: "closed",
      closedAt: context.date,
      disposition: FIXED,
    };
    await report(fake, fresh(12), runAt(1));
    expect(fake.reopens).toEqual([awaiting.number]);
    expect(awaitingIssues(fake)).toHaveLength(1);
    expectVisible(fake, fresh(12));
  });

  test("a closed standing issue that still lists families reopens without new overflow", async () => {
    const fake = fakeStore();
    await report(fake, fresh(12));
    const awaiting = awaitingIssues(fake).at(0);
    if (awaiting === undefined) throw new Error("No standing issue");
    const index = fake.issues.indexOf(awaiting);
    fake.issues[index] = {
      ...awaiting,
      state: "closed",
      closedAt: context.date,
      disposition: FIXED,
    };
    // A run that sees none of the waiting families still brings them back.
    await report(fake, fresh(1), runAt(1));
    expect(fake.reopens).toEqual([awaiting.number]);
    expect(fake.comments.at(0)?.comment).toContain(
      "2 families still wait for an issue of their own",
    );
    expectVisible(fake, fresh(12));
    // Once none waits, a closed standing issue stays closed.
    const cleared = fakeStore();
    await report(cleared, fresh(12));
    const standingIssue = awaitingIssues(cleared).at(0);
    if (standingIssue === undefined) throw new Error("No standing issue");
    await report(cleared, fresh(12), runAt(25));
    const position = cleared.issues.findIndex(
      ({ number }) => number === standingIssue.number,
    );
    cleared.issues[position] = {
      ...standingIssue,
      body: bodyOf(cleared, standingIssue.number),
      state: "closed",
      closedAt: at(26),
      disposition: FIXED,
    };
    await report(cleared, [comment()], runAt(27));
    expect(cleared.reopens).toEqual([]);
  });

  test("a long list of waiting families is compacted to a body GitHub accepts, every family kept", async () => {
    const family = (index: number): AwaitingFamily => ({
      key: JSON.stringify(["consumer-flow", `waiting ${index}`]),
      title: `Consumer flow: waiting family ${index}`,
      fingerprints: Array.from({ length: 40 }, (_, item) =>
        (index * 100 + item).toString(16).padStart(16, "0"),
      ),
      repro: "x".repeat(500),
      firstSeenRun: `${context.runUrl}/first`,
      lastSeenRun: `${context.runUrl}/last`,
    });
    const listing = (count: number): Issue => ({
      number: 5,
      title: AWAITING_TITLE,
      body: `<!-- fuzz-awaiting-families ${JSON.stringify(
        Array.from({ length: count }, (_, index) => family(index)),
      )} -->`,
      createdAt: OLD,
      state: "open",
      closedAt: null,
    });
    // Ten issues opened today: the next family waits too.
    const today = Array.from(
      { length: NEW_ISSUE_BRAKE },
      (_, index): Issue => ({
        ...openIssue(100 + index, `Consumer flow: today ${index}`),
        createdAt: context.date,
      }),
    );
    const fake = fakeStore([listing(100), ...today]);
    await report(fake, fresh(1));
    const body = bodyOf(fake, 5);
    expect(body.length).toBeLessThanOrEqual(CLASS_BODY_LIMIT);
    for (let index = 0; index < 100; index += 1)
      expect(body).toContain(`waiting family ${index} |`);
    expect(body).toContain("unexpected alpha state");

    // A list no body holds fails the run, after the summary named them.
    const told: number[] = [];
    const flooded = fakeStore([listing(2_000), ...today]);
    await expect(
      report(flooded, fresh(1), context, (families) =>
        told.push(families.length),
      ),
    ).rejects.toThrow("families wait for an issue, more than one issue body");
    expect(told).toEqual([1]);
  });

  test("two filers overlapping on one family open one issue between them", async () => {
    const fake = fakeStore();
    let created = (): void => {};
    const firstCreated = new Promise<void>((resolve) => {
      created = resolve;
    });
    // The first filer opens the issue between the second's two reads.
    const first = {
      ...fake.store,
      create: async (title: string, body: string) => {
        const issue = await fake.store.create(title, body);
        created();
        return issue;
      },
    };
    let reads = 0;
    const second = {
      ...fake.store,
      list: async () => {
        reads += 1;
        if (reads === 2) await firstCreated;
        return fake.store.list();
      },
    };
    const [one, two] = await Promise.all([
      fileClasses({
        findings: [familyCase(0)],
        context,
        store: first,
        known: new Map(),
      }),
      fileClasses({
        findings: [familyCase(1)],
        context: runAt(0, "nightly-swarm-fuzz"),
        store: second,
        known: new Map(),
      }),
    ]);
    expect(fake.created).toEqual([1]);
    expect(one.map(({ issue }) => issue)).toEqual(["#1"]);
    expect(two.map(({ issue }) => issue)).toEqual(["#1"]);
    expect(rowCount(bodyOf(fake, 1))).toBe(2);
  });

  test("a run counts the issues other runs opened after its first read", async () => {
    const fake = fakeStore();
    let release = (): void => {};
    const gate = new Promise<void>((resolve) => {
      release = resolve;
    });
    let reads = 0;
    const late = {
      ...fake.store,
      list: async () => {
        reads += 1;
        const listed = await fake.store.list();
        if (reads === 1) await gate;
        return listed;
      },
    };
    const first = fileClasses({
      findings: fresh(6),
      context,
      store: late,
      known: new Map(),
    });
    await report(fake, fresh(6, 6), runAt(1, "nightly-swarm-fuzz"));
    release();
    const filed = await first;
    const awaiting = awaitingIssues(fake);
    expect(awaiting).toHaveLength(1);
    expect(fake.created).toHaveLength(NEW_ISSUE_BRAKE + 1);
    expect(
      filed.filter(({ issue }) => issue === `#${awaiting.at(0)?.number}`),
    ).toHaveLength(2);
    expectVisible(fake, fresh(12));
  });

  test("holds across concurrent runs of every lane, and every family stays visible", async () => {
    let clock = context.date;
    const fake = fakeStore([], () => clock);
    // The workflows' `fuzz-failure-issues` concurrency group (queue: max)
    // runs one filer at a time, in arrival order.
    let group: Promise<unknown> = Promise.resolve();
    const inGroup = (job: () => Promise<unknown>): Promise<unknown> => {
      const queued = group.then(job);
      group = queued.catch(() => null);
      return queued;
    };
    const lanes = [
      "continuous-fuzz",
      "nightly-swarm-fuzz",
      "nightly-long-fuzz",
      "nightly-browser-input",
    ];
    const families = NAMES.flatMap((name) =>
      ["early", "late"].map((when) => ({
        test: "consumer flow plain / direct",
        message: `unexpected ${name} state ${when}`,
      })),
    );
    // Every lane finishes a run at once, each day; each sees every family.
    const fileDay = (day: number) =>
      Promise.all(
        lanes.map((lane, index) =>
          inGroup(async () => {
            const hours = day * 24 + index;
            clock = at(hours);
            const findings = families.map((failure, seed) =>
              failing(failure, day * 100 + index * 10 + seed),
            );
            await report(fake, findings, runAt(hours, lane));
            expectVisible(fake, findings);
          }),
        ),
      );
    for (let day = 0; day < 4; day += 1) {
      // oxlint-disable-next-line no-await-in-loop -- days follow each other
      await fileDay(day);
    }
    const opened = fake.issues
      .filter((issue) => !isAwaitingIssue(issue))
      .map(({ createdAt }) => Date.parse(createdAt));
    for (const start of opened) {
      const inWindow = opened.filter(
        (time) => time >= start && time < start + NEW_ISSUE_WINDOW_MS,
      );
      expect(inWindow.length).toBeLessThanOrEqual(NEW_ISSUE_BRAKE);
    }
    expect(opened).toHaveLength(families.length);
    const byFamily = new Map<string | undefined, number>();
    for (const issue of fake.issues.filter((item) => !isAwaitingIssue(item))) {
      const family = familyOfIssue(issue);
      byFamily.set(family, (byFamily.get(family) ?? 0) + 1);
    }
    expect([...byFamily.values()].every((count) => count === 1)).toBe(true);
    expect(byFamily.has(undefined)).toBe(false);
    expect(awaitingIssues(fake)).toHaveLength(1);
    expect(bodyOf(fake, awaitingIssues(fake).at(0)?.number ?? 0)).toContain(
      "No family is waiting.",
    );
  });
});

test("issue evidence preserves comparison details beyond the former row cutoff", async () => {
  const fake = fakeStore();
  const item = finding(
    11,
    "expect(received).toEqual(expected)\n" +
      "context\n".repeat(100) +
      "- Expected field: before\n+ Received field: after",
  );
  await report(fake, [item]);
  const body = fake.issues.at(0)?.body;
  expect(body).toContain("- Expected field: before");
  expect(body).toContain("+ Received field: after");
});

describe("close reasons decide what a recurring family does", () => {
  const MESSAGES = [
    "listLevel is 3, expected 2",
    "Numbering provenance missing for 4f2a",
    "Cannot repack invalid DOCX document model",
  ] as const;
  const FIXTURES = ["lists", "plain", "tables"] as const;
  const MODES = ["direct", "tracked-changes"] as const;
  /** Numbers of legacy-path class issues that nightly runs once reopened. */
  const CLASS_ISSUES = [1379, 1384, 1385] as const;
  const DISPOSITIONS = [
    { type: "fixed" },
    { type: "superseded" },
    { type: "duplicate" },
  ] as const satisfies readonly ClosedIssueDisposition[];
  const HOUR_MS = 60 * 60 * 1_000;
  const runContext = {
    ...context,
    runUrl: "https://github.com/stella/folio/actions/runs/18203344512",
    date: "2026-10-03T06:00:00Z",
  } satisfies Context;

  const findingArbitrary = fc.record({
    message: fc.constantFrom(...MESSAGES),
    fixture: fc.constantFrom(...FIXTURES),
    mode: fc.constantFrom(...MODES),
    seed: fc.integer({ min: 0, max: 2 ** 31 - 1 }),
    registered: fc.boolean(),
  });
  const issueArbitrary = fc.option(
    fc.oneof(
      fc.constant({ state: "open" } as const),
      fc.record({
        state: fc.constant("closed" as const),
        disposition: fc.constantFrom(...DISPOSITIONS),
        ageHours: fc.integer({ min: 0, max: 30 * 24 }),
      }),
    ),
  );

  test(
    "only a family fixed under 14 days ago reopens, a family has at most one open issue, registered fingerprints write nothing",
    async () => {
      await assertProperty(
        fc.property(
          fc.uniqueArray(findingArbitrary, {
            minLength: 1,
            maxLength: 8,
            selector: ({ message, fixture, mode }) =>
              `${message}\0${fixture}\0${mode}`,
          }),
          fc.tuple(issueArbitrary, issueArbitrary, issueArbitrary),
          async (generated, issueShapes) => {
            const findings = generated.map(({ message, fixture, mode, seed }) =>
              failing(
                { test: `consumer flow ${fixture} / ${mode}`, message },
                seed,
              ),
            );
            const known = new Map(
              generated.flatMap(({ registered }, index) => {
                const fingerprint =
                  findings.at(index)?.record.marker.fingerprint;
                return registered && fingerprint !== undefined
                  ? [[fingerprint, `#${1500 + index}`] as const]
                  : [];
              }),
            );
            const unregistered = findings.filter(
              ({ record }) => !known.has(record.marker.fingerprint),
            );
            const issues = issueShapes.flatMap((shape, index): Issue[] => {
              if (shape === null) return [];
              const message = MESSAGES[index] ?? MESSAGES[0];
              const sample = failing(
                { test: "consumer flow lists / direct", message },
                1,
              );
              const { marker } = sample.record;
              const key = escaped(
                failureClass(marker.test, marker.assertion).key,
              );
              const fields = {
                number: CLASS_ISSUES[index] ?? CLASS_ISSUES[0],
                title: `Consumer flow: ${message}`,
                body: `Owner notes\n<!-- fuzz-class: ${key} -->`,
                createdAt: OLD,
              };
              if (shape.state === "open")
                return [{ ...fields, state: "open", closedAt: null }];
              const closedAt =
                Date.parse(runContext.date) - shape.ageHours * HOUR_MS;
              return [
                {
                  ...fields,
                  state: "closed",
                  closedAt: new Date(closedAt).toISOString(),
                  disposition: shape.disposition,
                },
              ];
            });

            const full = fakeStore(issues);
            await fileClasses({
              findings,
              context: runContext,
              store: full.store,
              known,
            });

            // (1) Exactly the fixed issues closed under 14 days ago whose
            // family failed again reopen; every other closed issue stays closed.
            const failedFamilies = new Set(
              unregistered.map(
                ({ record: { marker } }) =>
                  failureClass(marker.test, marker.assertion).key,
              ),
            );
            const reopening = issues.flatMap((issue) =>
              issue.state === "closed" &&
              issue.disposition.type === "fixed" &&
              Date.parse(runContext.date) - Date.parse(issue.closedAt ?? "") <
                REOPEN_WITHIN_MS &&
              failedFamilies.has(familyOfIssue(issue) ?? "")
                ? [issue.number]
                : [],
            );
            expect(full.reopens.toSorted()).toEqual(reopening.toSorted());
            for (const issue of issues) {
              if (issue.state === "open" || reopening.includes(issue.number))
                continue;
              expect(
                full.issues.find(({ number }) => number === issue.number)
                  ?.state,
              ).toBe("closed");
            }
            // (2) Every family has at most one open issue.
            const open = full.issues
              .filter(({ state }) => state === "open")
              .map(familyOfIssue);
            expect(new Set(open).size).toBe(open.length);
            // (3) Registered fingerprints change nothing: filing only the
            // unregistered findings writes exactly the same.
            const twin = fakeStore(issues);
            await fileClasses({
              findings: unregistered,
              context: runContext,
              store: twin.store,
              known,
            });
            expect(full.created).toEqual(twin.created);
            expect(full.edits).toEqual(twin.edits);
            expect(full.reopens).toEqual(twin.reopens);
            expect(snapshot(full)).toBe(snapshot(twin));
            if (unregistered.length === 0) expect(writes(full)).toBe(0);
          },
        ),
        {
          id: "only a family fixed under 14 days ago reopens, a family has at most one open issue, registered fingerprints write nothing",
        },
      );
    },
    propertyTestTimeout(10_000),
  );
});
