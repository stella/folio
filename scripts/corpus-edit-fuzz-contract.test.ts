import { describe, expect, test } from "bun:test";

import {
  type EditFailure,
  type EditWorkerResult,
  parseWorkerOutput,
} from "../test/corpus-edit-fuzz-contract";

const failure = {
  class: "changed",
  signature: "0123456789abcdef",
  expected: "before",
  observed: "after",
  gaps: [],
  operations: [
    {
      mode: "direct",
      operation: { type: "insertText", text: "A", offset: 2 },
    },
  ],
} satisfies EditFailure;

const output = {
  status: "parsed",
  attempts: 3,
  failures: [failure],
} satisfies EditWorkerResult;

describe("edit worker output contract", () => {
  test("accepts parsed results and preserves operation-specific data", () => {
    expect(parseWorkerOutput(JSON.stringify(output))).toEqual(output);
  });

  test("rebuilds failures from declared fields and drops runner metadata", () => {
    const result = parseWorkerOutput(
      JSON.stringify({
        ...output,
        failures: [{ ...failure, document: "worker override", extra: true }],
      }),
    );
    expect(result.failures).toEqual([failure]);
    expect(result.failures[0]).not.toHaveProperty("document");
  });

  test("rejects invalid JSON and result states", () => {
    for (const text of [
      "",
      "{",
      JSON.stringify({ ...output, status: "unknown" }),
    ]) {
      expect(() => parseWorkerOutput(text)).toThrow();
    }
  });

  test("rejects invalid attempt counts and unparsed payloads", () => {
    const invalid = [
      { ...output, attempts: -1 },
      { ...output, attempts: 1.5 },
      { status: "parsed", failures: [] },
      { status: "unparsed", attempts: 1, failures: [] },
      { status: "unparsed", attempts: 0, failures: [failure] },
    ];
    for (const value of invalid) {
      expect(() => parseWorkerOutput(JSON.stringify(value))).toThrow();
    }
  });

  test("rejects malformed failure details and edit steps", () => {
    const invalidFailures = [
      {
        ...failure,
        operations: [{ ...failure.operations[0], mode: "preview" }],
      },
      {
        ...failure,
        operations: [{ mode: "direct", operation: { text: "A" } }],
      },
      { ...failure, operations: [null] },
      { ...failure, signature: 8 },
    ];
    for (const invalidFailure of invalidFailures) {
      expect(() =>
        parseWorkerOutput(
          JSON.stringify({ ...output, failures: [invalidFailure] }),
        ),
      ).toThrow();
    }
  });
});
