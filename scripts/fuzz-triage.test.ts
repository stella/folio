import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  failureMarker,
  failureRecord,
  writeFailureRecord,
} from "../test/consumer-scenarios/support/failure-fingerprints";
import { RUN_TRIGGER } from "./fuzz-failure-issues";
import {
  bucketFinding,
  DEFAULT_MAX_FILED,
  fileBuckets,
  planFiling,
} from "./fuzz-file-buckets";
import { fileClasses, type Issue, type IssueStore } from "./fuzz-issue-classes";
import {
  bucketRecords,
  collectFailureRecords,
  corpusDigest,
  mergeTriageRecords,
  parseTriageRecord,
  renderTriageHtml,
  replayRecord,
  toTriageRecord,
  type TriageRecord,
} from "./fuzz-triage";

const toolchain = { bun: "1.4.4", node: "24", platform: "linux", arch: "x64" };

const triage = (
  seed: number,
  {
    test: name = "packages/core/src/ai-edits/law.property.test.ts::law",
    message = '[invariant:review.accept-equals-direct] Accepting equals direct\n[0:insertion].author: "A" → undefined',
    operations = [{ type: "insertText" }, { type: "accept" }],
  }: { test?: string; message?: string; operations?: unknown[] } = {},
): TriageRecord => {
  const failure = new Error(message);
  const counterexample = [{ operations }, seed];
  const marker = failureMarker({
    test: name,
    seed,
    path: `${seed}:0`,
    repro: `PROPERTY_TEST_SEED=${seed} bun test ./law.property.test.ts`,
    failure,
    counterexample,
  });
  return toTriageRecord(
    failureRecord(marker, failure, { flow: counterexample }),
    {
      commit: "a".repeat(40),
      corpus: "c0ffee",
      toolchain,
      observedAt: "2026-11-29T10:00:00Z",
    },
  );
};

describe("triage records", () => {
  test("carry the commit, toolchain, corpus, seed, repro by value and root cause", () => {
    const record = triage(5);
    expect(record).toMatchObject({
      version: 1,
      commit: "a".repeat(40),
      toolchain,
      corpus: "c0ffee",
      seed: 5,
      path: "5:0",
      replays: { attempts: 0, reproduced: 0 },
    });
    expect(record.repro.counterexample).toEqual([
      { operations: [{ type: "insertText" }, { type: "accept" }] },
      5,
    ]);
    expect(record.repro.digest).toMatch(/^[0-9a-f]{16}$/u);
    expect(record.cause).toMatchObject({
      invariant: "review.accept-equals-direct",
      ops: "accept+insertText",
    });
  });

  test("round-trip through a JSON line; a forged signature is recomputed", () => {
    const record = triage(5);
    const line: unknown = JSON.parse(JSON.stringify(record));
    expect(parseTriageRecord(line)).toEqual(record);
    const forged = {
      ...record,
      cause: { ...record.cause, signature: "0".repeat(16) },
    };
    expect(parseTriageRecord(forged)?.cause.signature).toBe(
      record.cause.signature,
    );
    expect(parseTriageRecord({ version: 2 })).toBeNull();
  });

  test("rejects incomplete or contradictory saved records", () => {
    const record = triage(5);
    const marker = record.record.marker;
    const nestedRecord = record.record;

    const invalid = [
      {
        ...record,
        toolchain: {
          bun: toolchain.bun,
          node: toolchain.node,
          platform: toolchain.platform,
        },
      },
      {
        ...record,
        repro: { command: record.repro.command, digest: record.repro.digest },
      },
      { ...record, test: "other::test" },
      { ...record, seed: 6 },
      { ...record, path: "6:0" },
      { ...record, error: "different error" },
      { ...record, assertion: "different assertion" },
      {
        ...record,
        record: { ...nestedRecord, marker: { ...marker, test: "other::test" } },
      },
      { ...record, record: { ...nestedRecord, error: "different error" } },
    ];
    for (const candidate of invalid) {
      expect(parseTriageRecord(candidate)).toBeNull();
    }
  });

  test("checks replay counts and accepts negative seeds and nulls", () => {
    const record = triage(-5);
    expect(parseTriageRecord(record)?.seed).toBe(-5);

    const failure = new Error("[invariant:x.y] broke");
    const marker = failureMarker({
      test: "law.property.test.ts::law",
      seed: 0,
      repro: "bun test ./law.property.test.ts",
      failure,
    });
    const withoutFlow = toTriageRecord(failureRecord(marker, failure), {
      commit: "a".repeat(40),
      corpus: "c0ffee",
      toolchain,
    });
    expect(withoutFlow.repro.counterexample).toBeNull();
    expect(parseTriageRecord(withoutFlow)?.repro.counterexample).toBeNull();

    const invalidReplayCounts = [
      { attempts: -1, reproduced: 0 },
      { attempts: 1.5, reproduced: 1 },
      { attempts: Number.MAX_SAFE_INTEGER + 1, reproduced: 0 },
      { attempts: 2, reproduced: -1 },
      { attempts: 2, reproduced: 1.5 },
      { attempts: 2, reproduced: 3 },
    ];
    for (const replays of invalidReplayCounts) {
      expect(parseTriageRecord({ ...record, replays })).toBeNull();
    }
  });

  test("replays of one exact case merge into one record", () => {
    const one = { ...triage(5), replays: { attempts: 3, reproduced: 2 } };
    const again = { ...triage(5), replays: { attempts: 3, reproduced: 3 } };
    const merged = mergeTriageRecords([one, again]);
    expect(merged).toHaveLength(1);
    expect(merged[0]?.replays).toEqual({ attempts: 6, reproduced: 5 });
  });

  test("are collected from failure record directories and bare log markers", () => {
    const dir = mkdtempSync(path.join(tmpdir(), "fuzz-triage-"));
    try {
      const failure = new Error("[invariant:x.y] broke");
      const marker = failureMarker({
        test: "t::p",
        seed: 9,
        repro: "r",
        failure,
      });
      writeFailureRecord(dir, failureRecord(marker, failure));
      const other = failureMarker({
        test: "t::q",
        seed: 10,
        repro: "q",
        failure: new Error("[invariant:x.z] broke"),
      });
      const log = path.join(dir, "run.log");
      writeFileSync(
        log,
        `noise\nFOLIO_FAILURE ${JSON.stringify(marker)}\nFOLIO_FAILURE ${JSON.stringify(other)}\n`,
      );
      const records = collectFailureRecords([dir], [log]);
      expect(
        records.map(({ marker: m }) => m.seed).toSorted((a, b) => a - b),
      ).toEqual([9, 10]);
      expect(corpusDigest(dir)).toMatch(/^[0-9a-f]{16}$/u);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe("buckets", () => {
  test("group by root cause across tests and seeds; confirmation needs reproductions", () => {
    const records = [
      { ...triage(1), replays: { attempts: 3, reproduced: 3 } },
      triage(2, {
        test: "packages/core/src/ai-edits/other.property.test.ts::law",
      }),
      triage(3, {
        message: '[invariant:views.resolved] Views\n.text: "a" → "b"',
      }),
    ];
    const buckets = bucketRecords(records, 2);
    expect(buckets).toHaveLength(2);
    const [first, second] = buckets;
    expect(first?.records).toHaveLength(2);
    expect(first?.tests).toHaveLength(2);
    expect(first?.confirmed).toBe(true);
    expect(second?.confirmed).toBe(false);
  });

  test("render a static page with every bucket, escaped", () => {
    const html = renderTriageHtml(
      bucketRecords([
        triage(1, { message: "[invariant:x.y] <script>alert(1)</script>" }),
      ]),
      "2026-11-29T10:00:00Z",
    );
    expect(html).toContain("<title>Fuzz triage</title>");
    expect(html).toContain("1 buckets, 0 confirmed, 1 distinct cases");
    expect(html).not.toContain("<script>");
    expect(html).toContain("&lt;script&gt;");
  });
});

describe("replays", () => {
  test("count runs that fail with the same root cause, not any failure", () => {
    const record = triage(1);
    const same = `FOLIO_FAILURE ${JSON.stringify(record.record.marker)}`;
    const otherMarker = triage(1, { message: "[invariant:other.law] Other" })
      .record.marker;
    const outputs = [
      { exitCode: 1, output: same },
      { exitCode: 1, output: `FOLIO_FAILURE ${JSON.stringify(otherMarker)}` },
      { exitCode: 0, output: same },
    ];
    const replayed = replayRecord(record, 3, () => {
      const next = outputs.shift();
      if (next === undefined) throw new Error("too many runs");
      return next;
    });
    expect(replayed.replays).toEqual({ attempts: 3, reproduced: 1 });
  });
});

describe("filing buckets", () => {
  const bucketsOf = (count: number) =>
    bucketRecords(
      Array.from({ length: count }, (_, index) => ({
        ...triage(index, {
          // One family; the field name gives each case its own fingerprint.
          message: `[invariant:law.n${index}] Law ${index}\n.${String.fromCodePoint(97 + index)}: 1 → 2`,
        }),
        replays: { attempts: 3, reproduced: 3 },
      })),
    );

  const store = () => {
    const issues: Issue[] = [];
    const created: string[] = [];
    const edits: number[] = [];
    const value: IssueStore = {
      list: () => Promise.resolve([...issues]),
      create: (title, body) => {
        const issue: Issue = {
          number: issues.length + 100,
          title,
          body,
          createdAt: "2026-10-01T00:00:00Z",
          state: "open",
          closedAt: null,
        };
        issues.push(issue);
        created.push(title);
        return Promise.resolve(issue);
      },
      edit: (number, body) => {
        const issue = issues.find((item) => item.number === number);
        if (issue === undefined) throw new Error("Missing issue");
        issue.body = body;
        edits.push(number);
        return Promise.resolve();
      },
      reopen: () => Promise.reject(new Error("reopened")),
    };
    return { issues, created, edits, value };
  };

  const context = {
    runUrl: null,
    sha: null,
    source: "local fuzz triage",
    date: "2026-11-29T10:00:00Z",
    lane: "local-triage",
    trigger: RUN_TRIGGER.manual,
  };

  test("files at most K confirmed, untracked buckets, one issue per family", async () => {
    const buckets = bucketsOf(DEFAULT_MAX_FILED + 2);
    const fake = store();
    const plan = planFiling(buckets, [], DEFAULT_MAX_FILED);
    expect(plan.file).toHaveLength(DEFAULT_MAX_FILED);
    expect(plan.deferred).toHaveLength(2);
    // Every bucket fails one property: one family, one issue.
    expect(await fileBuckets(plan, fake.value, context)).toEqual(["#100"]);
    expect(fake.created).toHaveLength(1);

    // A second run skips what is tracked now; the deferred ones add rows.
    const next = planFiling(buckets, fake.issues, DEFAULT_MAX_FILED);
    expect(next.tracked).toHaveLength(DEFAULT_MAX_FILED);
    expect(next.file).toHaveLength(2);
    expect(await fileBuckets(next, fake.value, context)).toEqual(["#100"]);
    expect(fake.created).toHaveLength(1);
    expect(fake.edits).toEqual([100]);
  });

  test("a fixed issue sharing a bucket's root cause does not keep the bucket from filing", async () => {
    const buckets = bucketsOf(1);
    const fake = store();
    await fileBuckets(planFiling(buckets, [], 5), fake.value, context);
    // Its cases are rows of the open issue: nothing to add.
    expect(planFiling(buckets, fake.issues, 5).tracked).toHaveLength(1);
    const filed = fake.issues.at(0);
    if (filed === undefined) throw new Error("Missing issue");
    const closed: Issue = {
      ...filed,
      state: "closed",
      closedAt: "2026-11-01T00:00:00Z",
      disposition: { type: "fixed" },
    };
    const plan = planFiling(buckets, [closed], 5);
    expect(plan.tracked).toEqual([]);
    expect(plan.file).toHaveLength(1);
  });

  test("filing buckets while a CI run files the same family opens one issue", async () => {
    const [bucket, other] = bucketsOf(2);
    if (bucket === undefined || other === undefined)
      throw new Error("Missing buckets");
    const fake = store();
    let created = (): void => {};
    const ciCreated = new Promise<void>((resolve) => {
      created = resolve;
    });
    let reads = 0;
    const local = {
      ...fake.value,
      list: async () => {
        reads += 1;
        if (reads === 2) await ciCreated;
        return fake.value.list();
      },
    };
    const ci = {
      ...fake.value,
      create: async (title: string, body: string) => {
        const issue = await fake.value.create(title, body);
        created();
        return issue;
      },
    };
    const [filed] = await Promise.all([
      fileBuckets(
        { file: [bucket], tracked: [], unconfirmed: [], deferred: [] },
        local,
        context,
      ),
      fileClasses({
        findings: [bucketFinding(other)],
        context: { ...context, lane: "continuous-fuzz" },
        store: ci,
        known: new Map(),
      }),
    ]);
    expect(fake.created).toHaveLength(1);
    expect(filed).toEqual(["#100"]);
    expect(fake.edits).toEqual([100]);
  });

  test("unconfirmed buckets are never filed", () => {
    const plan = planFiling(bucketRecords([triage(1)]), [], 5);
    expect(plan.file).toEqual([]);
    expect(plan.unconfirmed).toHaveLength(1);
  });

  test("a bucket's finding lists its smallest case first", () => {
    const [bucket] = bucketRecords([
      triage(1, { operations: [{ type: "a" }, { type: "b" }, { type: "c" }] }),
      triage(2, {
        operations: [
          { type: "a" },
          { type: "b" },
          { type: "c" },
          { type: "c" },
        ],
      }),
    ]);
    if (bucket === undefined) throw new Error("Missing bucket");
    expect(bucketFinding(bucket).records.at(0)?.marker.seed).toBe(1);
  });
});
