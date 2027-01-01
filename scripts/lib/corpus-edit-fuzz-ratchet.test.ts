import { expect, test } from "bun:test";

import {
  baselineOf,
  caseIdentity,
  compareBaseline,
  type EditBaseline,
  editBaseline,
  type EditCase,
  type EditReport,
  editReport,
} from "./corpus-edit-fuzz-ratchet";

const original: EditCase = {
  document: "public-corpus/test-data/document/example.docx",
  sha256: "4409a5e95d229c5ab94fb24aac1a53ee47d0d66c9e75b7f39d80f10c218abedb",
  seed: 1141482985,
  class: "outcome",
  signature: "outcome:commentOnRange:comment",
  expected: "requested outcome after save and reopen",
  observed:
    "comment mismatch (diagnostic SHA-256 47295dfba12e0c86429afd2b446ba8c087d3d44e3a3bb37eb03d6400bcec7310)",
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
  schemaVersion: 2,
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

const baseline = (cases: EditCase[]): EditBaseline => ({
  schemaVersion: 3,
  lockDigest: "pinned-lock",
  identities: cases.map(caseIdentity),
});

test("a new failure cannot replace an old one under the same class and count", () => {
  const changed = {
    ...original,
    sha256: "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa",
  };
  const result = compareBaseline([report([changed])], baseline([original]));
  expect(result.introduced).toEqual([caseIdentity(changed)]);
  expect(result.missing).toEqual([caseIdentity(original)]);
});

test("volatile SDK diagnostic hashes do not change a failure identity", () => {
  expect(
    caseIdentity({ ...original, observed: "another diagnostic SHA-256" }),
  ).toBe(caseIdentity(original));
});

test("generated block ids and content hashes do not change a failure identity", () => {
  const withDifferentGeneratedIds: EditCase = {
    ...original,
    operations: [
      {
        mode: "tracked-changes",
        operation: {
          type: "commentOnRange",
          range: {
            type: "textRange",
            story: "main",
            blockId: "99999999",
            startOffset: 43,
            endOffset: 47,
            selectedTextHash: "differenthash",
          },
          comment: { text: "Payment delivery delivery." },
        },
      },
    ],
  };
  expect(caseIdentity(withDifferentGeneratedIds)).toBe(caseIdentity(original));

  const withPrecondition = (
    blockId: string,
    blockContentHash: string,
  ): EditCase => ({
    ...original,
    signature: "outcome:replaceInBlock:text",
    operations: [
      {
        mode: "direct",
        operation: {
          type: "replaceInBlock",
          blockId,
          find: "a",
          replace: "b",
          precondition: { blockContentHash },
        },
      },
    ],
  });
  expect(caseIdentity(withPrecondition("11111111", "aaaa"))).toBe(
    caseIdentity(withPrecondition("22222222", "bbbb")),
  );
});

test("distinct operations in the same document keep distinct identities", () => {
  const shiftedOffset: EditCase = {
    ...original,
    operations: [
      {
        mode: "tracked-changes",
        operation: {
          type: "commentOnRange",
          range: {
            type: "textRange",
            story: "main",
            blockId: "42503136",
            startOffset: 44,
            endOffset: 47,
            selectedTextHash: "hyks5xo",
          },
          comment: { text: "Payment delivery delivery." },
        },
      },
    ],
  };
  expect(caseIdentity(shiftedOffset)).not.toBe(caseIdentity(original));
});

test("a duplicate case is not hidden by the identity set", () => {
  const result = compareBaseline(
    [report([original, original])],
    baseline([original]),
  );
  expect(result.duplicates).toEqual([caseIdentity(original)]);
});

test("a timeout is no failure, and its document's cases are not missing", () => {
  const timeout = {
    document: original.document,
    sha256: original.sha256,
    seed: original.seed,
    reason: "timeout" as const,
    detail: "120000ms deadline",
    durationMs: 120_004,
  };
  const result = compareBaseline([report([], [timeout])], baseline([original]));
  expect(result.missing).toEqual([]);
  expect(result.crashed).toEqual([]);
  expect(result.introduced).toEqual([]);
});

test("a crashed worker always fails", () => {
  const crash = {
    document: original.document,
    sha256: original.sha256,
    seed: original.seed,
    reason: "worker" as const,
    detail: "stderr SHA-256 0",
    durationMs: 900,
  };
  expect(
    compareBaseline([report([original], [crash])], baseline([original]))
      .crashed,
  ).toEqual([crash]);
});

test("a recorded baseline matches the run it came from", () => {
  const run = report([original]);
  const recorded = baselineOf([run]);
  expect(recorded.identities).toEqual([caseIdentity(original)]);
  expect(compareBaseline([run], recorded)).toEqual({
    introduced: [],
    missing: [],
    duplicates: [],
    crashed: [],
  });
});

test("a partial shard set cannot claim a full corpus result", () => {
  const first = { ...report([original]), shard: "1/4" };
  const second = { ...report([]), shard: "2/4" };
  expect(() => compareBaseline([first, second], baseline([original]))).toThrow(
    "every shard exactly once",
  );
});

test("decoding preserves the serialized operation used for failure identities", () => {
  const entry = {
    ...original,
    operations: [
      { mode: "direct", operation: { text: "A", type: "insertText" } },
    ],
  } satisfies EditCase;
  const decoded = editReport.parse(report([entry]));
  expect(decoded.cases.map(caseIdentity)).toEqual([caseIdentity(entry)]);
  expect(editBaseline.parse(baseline([entry]))).toEqual(baseline([entry]));
});

test("rejects malformed saved reports and baseline identities", () => {
  const data = report([original]);
  for (const change of [
    { attempts: -1 },
    { counts: { outcome: "1" } },
    { cases: [{ ...original, seed: -1 }] },
    { incomplete: [{ reason: "worker" }] },
  ]) {
    expect(() => editReport.parse({ ...data, ...change })).toThrow();
  }
  expect(() =>
    editBaseline.parse({ ...baseline([]), identities: [42] }),
  ).toThrow();
});
