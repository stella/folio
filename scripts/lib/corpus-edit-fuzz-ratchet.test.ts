import { expect, test } from "bun:test";

import {
  type BaselineFinding,
  baselineOf,
  caseIdentity,
  compareBaseline,
  type EditBaseline,
  editBaseline,
  type EditCase,
  type EditReport,
  editReport,
  gapCounts,
  type Incomplete,
  isMatch,
} from "./corpus-edit-fuzz-ratchet";

const original: EditCase = {
  document: "public-corpus/test-data/document/example.docx",
  sha256: "4409a5e95d229c5ab94fb24aac1a53ee47d0d66c9e75b7f39d80f10c218abedb",
  seed: 1141482985,
  class: "outcome",
  signature: "outcome:commentOnRange:comment",
  expected: "requested outcome after save and reopen",
  observed: "no comment among []",
  gaps: [],
  operations: [
    {
      mode: "tracked-changes",
      operation: {
        type: "commentOnRange",
        range: {
          type: "textRange",
          story: "main",
          blockId: "42503136",
          startOffset: 43,
          endOffset: 47,
          selectedTextHash: "hyks5xo",
        },
        comment: { text: "Payment delivery delivery." },
      },
    },
  ],
};

const report = (
  cases: EditCase[],
  incomplete: EditReport["incomplete"] = [],
): EditReport => ({
  schemaVersion: 3,
  lockDigest: "pinned-lock",
  shard: null,
  sample: null,
  documents: 1,
  parsed: 1,
  attempts: 1,
  counts: {},
  cases,
  incomplete,
});

const recorded = ({
  document,
  sha256,
  signature,
  observed,
}: EditCase): BaselineFinding => ({
  document,
  sha256,
  signature,
  cause: "The comment covers less than was asked.",
  verdict: "defect",
  observed,
});

const baseline = (
  cases: EditCase[],
  counts: Partial<Pick<EditBaseline, "gaps" | "timeouts">> = {},
): EditBaseline => ({
  schemaVersion: 4,
  lockDigest: "pinned-lock",
  timeouts: 0,
  gaps: {},
  findings: cases.map(recorded),
  ...counts,
});

const incomplete = (reason: Incomplete["reason"]): Incomplete => ({
  document: original.document,
  sha256: original.sha256,
  seed: original.seed,
  reason,
  detail: "",
  durationMs: 120_004,
});

const gap = (...gaps: string[]): EditCase => ({
  ...original,
  class: "oracle-gap",
  signature: "oracle-gap:splitBlock:result",
  gaps,
});

test("a new finding does not stand in for a recorded one", () => {
  for (const change of [
    { sha256: "a".repeat(64) },
    { signature: "outcome:commentOnRange:text" },
  ]) {
    const changed = { ...original, ...change };
    const result = compareBaseline([report([changed])], baseline([original]));
    expect(result.introduced).toEqual([changed]);
    expect(result.missing).toEqual([recorded(original)]);
    expect(isMatch(result)).toBe(false);
  }
});

test("a finding stays the same under other block ids and diagnostics", () => {
  const [step] = original.operations;
  if (!step) throw new Error("The example has no step");
  const renamed: EditCase = {
    ...original,
    observed: "another diagnostic",
    operations: [
      { ...step, operation: { type: "commentOnRange", blockId: "7F3E8288" } },
    ],
  };
  expect(caseIdentity(renamed)).toBe(caseIdentity(original));
  expect(
    isMatch(compareBaseline([report([renamed])], baseline([original]))),
  ).toBe(true);
});

test("a gap is counted by kind and may not grow", () => {
  const pending = (id: string) => gap(`splitBlock: block ${id} has a join`);
  const run = report([pending("7F3E8288"), pending("2FC9069E")]);
  const gaps = { "block has a join": 2 };
  expect(gapCounts([run])).toEqual(gaps);
  expect(isMatch(compareBaseline([run], baseline([], { gaps })))).toBe(true);

  const more = compareBaseline(
    [run],
    baseline([], { gaps: { "block has a join": 1, "merged cells": 9 } }),
  );
  expect(more.grown).toEqual([
    { name: "gap: block has a join", was: 1, now: 2 },
  ]);
  expect(more.shrunk).toEqual([{ name: "gap: merged cells", was: 9, now: 0 }]);
  expect(isMatch(more)).toBe(false);
});

test("a gap of a new kind fails, and a fall does not", () => {
  const run = report([gap("splitBlock: a new kind")]);
  expect(isMatch(compareBaseline([run], baseline([])))).toBe(false);
  expect(
    isMatch(
      compareBaseline([report([])], baseline([], { gaps: { "a kind": 3 } })),
    ),
  ).toBe(true);
});

test("a file that timed out has no missing findings, and the count may not grow", () => {
  const run = report([], [incomplete("timeout")]);
  const same = compareBaseline([run], baseline([original], { timeouts: 1 }));
  expect(same.missing).toEqual([]);
  expect(isMatch(same)).toBe(true);
  const more = compareBaseline([run], baseline([original]));
  expect(more.grown).toEqual([{ name: "timeouts", was: 0, now: 1 }]);
  expect(isMatch(more)).toBe(false);
});

test("a crashed worker always fails", () => {
  const crash = incomplete("worker");
  const result = compareBaseline(
    [report([original], [crash])],
    baseline([original]),
  );
  expect(result.crashed).toEqual([crash]);
  expect(isMatch(result)).toBe(false);
});

test("a recorded baseline keeps known causes and wants one for each new finding", () => {
  const added = { ...original, sha256: "a".repeat(64) };
  const run = report([original, added, gap("a kind")], [incomplete("timeout")]);
  const written = baselineOf([run], [recorded(original)]);
  expect(written.timeouts).toBe(1);
  expect(written.gaps).toEqual({ "a kind": 1 });
  expect(written.findings).toContainEqual(recorded(original));
  expect(written.findings).toContainEqual({
    ...recorded(added),
    cause: "",
    verdict: "unjudged",
  });
  expect(isMatch(compareBaseline([run], written))).toBe(true);
  expect(() => editBaseline.parse(written)).toThrow("needs a cause");
});

test("a partial shard set cannot claim a full corpus result", () => {
  const first = { ...report([original]), shard: "1/4" };
  const second = { ...report([]), shard: "2/4" };
  expect(() => compareBaseline([first, second], baseline([original]))).toThrow(
    "every shard exactly once",
  );
});

test("a baseline names each finding once", () => {
  expect(() =>
    compareBaseline([report([original])], baseline([original, original])),
  ).toThrow("twice");
});

test("rejects malformed saved reports and baselines", () => {
  const data = report([original]);
  expect(editReport.parse(data)).toEqual(data);
  for (const change of [
    { attempts: -1 },
    { counts: { outcome: "1" } },
    { cases: [{ ...original, seed: -1 }] },
    { incomplete: [{ reason: "worker" }] },
  ]) {
    expect(() => editReport.parse({ ...data, ...change })).toThrow();
  }
  const valid = baseline([original]);
  expect(editBaseline.parse(valid)).toEqual(valid);
  for (const change of [
    { findings: [42] },
    { findings: [{ ...recorded(original), verdict: "accepted" }] },
    { timeouts: -1 },
  ]) {
    expect(() => editBaseline.parse({ ...valid, ...change })).toThrow();
  }
});
