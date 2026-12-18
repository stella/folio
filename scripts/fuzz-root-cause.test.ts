import { describe, expect, test } from "bun:test";

import { failureMarker } from "../test/consumer-scenarios/support/failure-fingerprints";
import {
  exactReproHash,
  failingStep,
  invariantOf,
  isRootCauseSignature,
  moduleOfTest,
  operationKinds,
  rootCauseOf,
  rootCauseSignature,
  stepOps,
  topEngineFrame,
  typedDelta,
  withSignature,
} from "../test/consumer-scenarios/support/root-cause";
import { extractFailureMarkers } from "./failure-fingerprints";

const withStack = (message: string, frames: readonly string[]): Error => {
  const error = new Error(message);
  error.stack = [
    `Error: ${message}`,
    ...frames.map((frame) => `    at ${frame}`),
  ].join("\n");
  return error;
};

const BARE_DIFF = [
  "expect(received).toEqual(expected) // deep equality",
  "",
  "- Expected  - 1",
  "+ Received  + 1",
  "",
  "  Object {",
  '-   "type": "insertion",',
  '+   "type": "deletion",',
  '    "text": "alpha",',
  "  }",
].join("\n");

describe("invariantOf", () => {
  test("a named symptom names its invariant on any line of the cause chain", () => {
    const failure = new Error("Property failed after 3 tests", {
      cause: new Error("[invariant:review.accept-equals-direct] Accepting …"),
    });
    expect(invariantOf(failure)).toBe("review.accept-equals-direct");
  });

  test("consumer invariants and refusals keep their own ids", () => {
    expect(
      invariantOf(new Error("[batchSequential] batch → one at a time")),
    ).toBe("consumer.batchSequential");
    expect(
      invariantOf(
        new Error(
          "Unregistered canonical refusal: invalidRequest: A row already carries a structural revision.",
        ),
      ),
    ).toBe(
      "refusal:invalidRequest:A row already carries a structural revision.",
    );
  });

  test("node's deep equality is a bare matcher too", () => {
    expect(
      invariantOf(new Error("Expected values to be strictly deep-equal:\n+ a")),
    ).toBe("unnamed:deepStrictEqual");
  });

  test("a bare matcher is unnamed, by matcher", () => {
    expect(invariantOf(new Error(BARE_DIFF))).toBe("unnamed:toEqual");
    expect(
      invariantOf(new Error("expect(received).toStrictEqual(expected)")),
    ).toBe("unnamed:toStrictEqual");
  });

  test("a thrown engine error keeps its type, values left out", () => {
    expect(invariantOf(new TypeError("Cannot read 3 of undefined"))).toBe(
      "throws:TypeError:Cannot read <n> of undefined",
    );
  });
});

describe("typedDelta", () => {
  test("difference lines keep paths and kinds of value, not values", () => {
    const failure = new Error(
      [
        "[directTracked] differs",
        '[2].text: "alpha" → "beta"',
        '[4:insertion].author: "A" → undefined',
      ].join("\n"),
    );
    expect(typedDelta(failure)).toBe(
      "[].text text→text; [insertion].author text→∅",
    );
  });

  test("a bare matcher's diff gives the keys and kinds it removed and added", () => {
    expect(typedDelta(new Error(BARE_DIFF))).toBe(
      "+type:deletion; -type:insertion",
    );
  });

  test("two seeds of one diff share the delta", () => {
    const other = BARE_DIFF.replace("alpha", "omega");
    expect(typedDelta(new Error(other))).toBe(typedDelta(new Error(BARE_DIFF)));
  });
});

describe("subsystem", () => {
  test("the top engine frame owns a thrown failure; test frames are skipped", () => {
    const failure = withStack("boom", [
      "check (/w/folio/packages/core/src/ai-edits/batchOverlap.test.ts:10:3)",
      "resolve (/w/folio/packages/docx-core/src/ops/resolve.ts:120:5)",
      "apply (/w/folio/packages/core/src/canonical/session.ts:9:1)",
    ]);
    expect(topEngineFrame(failure)).toBe("docx-core/ops/resolve");
  });

  test("without an engine frame the module under test owns it", () => {
    expect(
      moduleOfTest(
        "packages/docx-core/src/ops/__tests__/review.property.test.ts::L3",
      ),
    ).toBe("docx-core/ops");
    expect(moduleOfTest("consumer flow lists.docx / tracked")).toBe("consumer");
  });
});

describe("operation kinds", () => {
  test("only arrays under operation keys count; a step's kinds are distinct and sorted", () => {
    const counterexample = [
      { blocks: [{ type: "paragraph" }, { type: "table" }] },
      {
        operations: [
          { type: "insertText" },
          { type: "insertText" },
          { type: "deleteBlock" },
        ],
      },
      { steps: ["accept", "save"] },
    ];
    expect(operationKinds(counterexample)).toEqual([
      "insertText",
      "insertText",
      "deleteBlock",
      "accept",
      "save",
    ]);
    expect(stepOps(operationKinds(counterexample))).toBe(
      "accept+deleteBlock+insertText+save",
    );
  });

  test("a minimized flow's failing step is its last", () => {
    expect(
      failingStep(
        "deleteBlock > accept one > commentOnRange > insertAfterBlock",
      ),
    ).toBe("insertAfterBlock");
    expect(failingStep("insertAfterBlock+insertBeforeBlock")).toBe(
      "insertAfterBlock+insertBeforeBlock",
    );
  });
});

describe("root-cause signature", () => {
  const stackFrames = [
    "resolve (/w/folio/packages/docx-core/src/ops/resolve.ts:120:5)",
  ];
  const counterexample = {
    operations: [{ type: "insertText" }, { type: "accept" }],
  };

  test("the test, fixture and seed are not part of it", () => {
    const failure = withStack(BARE_DIFF, stackFrames);
    const one = rootCauseOf({
      test: "packages/core/src/a.property.test.ts::one",
      failure,
      counterexample,
    });
    const two = rootCauseOf({
      test: "consumer flow other.docx / tracked",
      failure,
      counterexample: { ...counterexample, fixture: { blocks: [] } },
    });
    expect(rootCauseSignature(one)).toBe(rootCauseSignature(two));
  });

  test("a named invariant's steps before the failing one and its delta are not part of it", () => {
    const failure = (delta: string) =>
      new Error(
        `step 3: [batchSequential] the batch differs:\n  batch → one at a time ${delta}`,
      );
    const one = rootCauseOf({
      test: "consumer flow plain / tracked-changes",
      failure: failure('.blocks[4].kind: "paragraph" → "listItem"'),
      flow: "deleteBlock > accept one > commentOnRange > insertAfterBlock",
    });
    const two = rootCauseOf({
      test: "consumer flow lists / direct",
      failure: failure('.blocks[2].text: "a" → "b"'),
      flow: "mergeBlockWithNext > insertAfterBlock",
    });
    expect(one.invariant).toBe("consumer.batchSequential");
    expect(one.delta).not.toBe(two.delta);
    expect(rootCauseSignature(one)).toBe(rootCauseSignature(two));
    const other = rootCauseOf({
      test: "consumer flow lists / direct",
      failure: failure('.blocks[2].text: "a" → "b"'),
      flow: "insertAfterBlock > deleteBlock+insertBeforeBlock",
    });
    expect(rootCauseSignature(other)).not.toBe(rootCauseSignature(two));
  });

  test("two defects behind one bare matcher split by delta", () => {
    const one = rootCauseOf({ test: "t", failure: new Error(BARE_DIFF) });
    const two = rootCauseOf({
      test: "t",
      failure: new Error(
        BARE_DIFF.replace(
          '-   "type": "insertion",\n+   "type": "deletion",',
          '-   "author": "A",',
        ),
      ),
    });
    expect(rootCauseSignature(one)).not.toBe(rootCauseSignature(two));
  });

  test("a signature that does not hash its parts is refused", () => {
    const cause = withSignature(
      rootCauseOf({ test: "t", failure: new Error("x") }),
    );
    expect(isRootCauseSignature(cause)).toBe(true);
    expect(isRootCauseSignature({ ...cause, ops: "forged" })).toBe(false);
  });

  test("the exact repro hash tells seeds apart", () => {
    const base = { test: "t", path: "1:2", counterexample };
    expect(exactReproHash({ ...base, seed: 1 })).not.toBe(
      exactReproHash({ ...base, seed: 2 }),
    );
  });

  test("markers carry the cause and the exact hash through the log line", () => {
    const marker = failureMarker({
      test: "packages/core/src/ai-edits/x.property.test.ts::law",
      seed: 7,
      path: "3:1",
      repro: "PROPERTY_TEST_SEED=7 bun test ./x.property.test.ts",
      failure: new Error(BARE_DIFF),
      counterexample,
    });
    expect(marker.cause).toMatchObject({
      invariant: "unnamed:toEqual",
      ops: "accept+insertText",
      subsystem: "core/ai-edits",
    });
    const [parsed] = extractFailureMarkers(
      `FOLIO_FAILURE ${JSON.stringify(marker)}`,
    );
    expect(parsed?.cause).toEqual(marker.cause);
    expect(parsed?.exact).toBe(marker.exact);
    const [forged] = extractFailureMarkers(
      `FOLIO_FAILURE ${JSON.stringify({ ...marker, cause: { ...marker.cause, delta: "x" } })}`,
    );
    expect(forged?.cause).toBeUndefined();
  });
});
