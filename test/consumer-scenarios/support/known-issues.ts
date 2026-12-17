/**
 * Scenarios that reproduce an open issue run as expected failures: each must
 * still fail, with an error matching the issue's symptom. When the fix lands
 * the scenario passes, the expected failure fails ("no longer reproduces"),
 * and the marker is removed so the scenario guards the fix from then on.
 */

import assert from "node:assert/strict";
import { test } from "node:test";
import { isDeepStrictEqual } from "node:util";

import type { ReviewerEngine } from "./documents.ts";
import { holdFailureMarkers } from "./failure-fingerprints.ts";
import type { Relation } from "./metamorphic.ts";

export const OPEN_ISSUES = {} as const;

/**
 * Found by these scenarios and not yet filed or fixed; each has a minimal
 * repro in the scenario that pins it.
 */
export const FINDINGS = {
  MARKDOWN_DROPS_TEXT_BOX:
    "docxToMarkdown writes nothing of a text box's paragraphs, which getContent() and read_document list as blocks (support/readers.ts leaves them out of the Markdown comparison until fixed)",
  COMPARE_REDLINE_FLATTENS_INSERTED_INLINES:
    "folio compare of a revision that inserts a paragraph holding an inline content control writes the inserted text as plain runs: accepted, the paragraph has the text but not the control (scripts/structure-oracle.test.ts)",
  BATCH_PLACES_BEFORE_THE_JOINS_NEW_END:
    "a block put after an emptied paragraph whose pending join an earlier block of the batch ends further on lands right after the paragraph; one at a time it lands after that earlier block (scenarios/batch-order.test.ts)",
  BATCH_STYLES_BY_THE_JOIN_IT_READ:
    "a block put before a paragraph pending deletion whose pending join an earlier block of the batch starts again copies the paragraph the join ended in; one at a time it copies the paragraph it names (scenarios/batch-order.test.ts)",
} as const;

export type OpenIssue = keyof typeof OPEN_ISSUES;
export type Finding = keyof typeof FINDINGS;

const describeKnown = (known: OpenIssue | Finding): string =>
  typeof known === "number"
    ? `#${known} (${OPEN_ISSUES[known]})`
    : `${known} (${FINDINGS[known]})`;

/**
 * operations.test.ts runs (fixture / mode) whose operation sequence reaches a
 * finding; they run as expected failures there.
 */
export const KNOWN_FAILING_OPERATION_RUNS: readonly {
  fixture: string;
  mode: string;
  finding: Finding;
}[] = [];

/**
 * Seeded flows (support/fuzz.ts) that reproduce a finding. The default fuzz
 * run skips them and known-issues.test.ts runs them as expected failures.
 */
export const KNOWN_FAILING_FLOWS: readonly {
  seed: number;
  steps: number;
  finding: Finding;
  reason: string;
  /** The flow kind (support/fuzz.ts); `"random"` when absent. */
  kind?: "random" | "collisions";
  /** The generation (support/fuzz.ts); `"targeted"` when absent. */
  generation?: "targeted" | "legacy";
  /** Required relation for a finding; the scenario is omitted when disabled. */
  relation?: Relation;
}[] = [];

/** How each finding fails a scenario, so an expected failure fails for that reason only. */
type FailureSymptom = RegExp | ((failure: unknown) => boolean);

export const matchesFailureSymptom = (
  finding: string,
  symptom: FailureSymptom | undefined,
  failure: unknown,
): boolean => {
  assert.ok(
    Object.hasOwn(FINDINGS, finding) && symptom !== undefined,
    `Unknown expected-failure finding: ${String(finding)}`,
  );
  if (typeof symptom === "function") return symptom(failure);
  return symptom.test(
    failure instanceof Error ? failure.message : String(failure),
  );
};

/** The pending blocks of a document read as `{ live, accepted }`. */
const describeBlocks = (read: unknown): string[] | undefined => {
  if (typeof read !== "object" || read === null || !("live" in read))
    return undefined;
  const { live } = read;
  return Array.isArray(live)
    ? live.map(
        (block: { text?: unknown; styleId?: unknown } | null | undefined) =>
          `${String(block?.styleId ?? "plain")}: ${String(block?.text)}`,
      )
    : undefined;
};

/** A comparison of two reads that fails with exactly these pending blocks. */
const listsDiffer =
  (oneAtATime: readonly string[], batch: readonly string[]) =>
  (failure: unknown): boolean =>
    failure instanceof assert.AssertionError &&
    isDeepStrictEqual(describeBlocks(failure.actual), oneAtATime) &&
    isDeepStrictEqual(describeBlocks(failure.expected), batch);

export const FINDING_SYMPTOMS: Record<Finding, FailureSymptom> = {
  MARKDOWN_DROPS_TEXT_BOX: /docxToMarkdown writes no text-box paragraph/u,
  COMPARE_REDLINE_FLATTENS_INSERTED_INLINES:
    /redline accepted: main: text .*expected "[^"]*⟦(?:H|S|F:[A-Z]+)⟧/u,
  BATCH_PLACES_BEFORE_THE_JOINS_NEW_END: listsDiffer(
    [
      "Heading2: ",
      "plain: Words 1.",
      "plain: insertAfterBlock 1.",
      "plain: insertAfterBlock 0.",
      "Heading2: Words 2.",
    ],
    [
      "Heading2: ",
      "Heading2: insertAfterBlock 0.",
      "plain: Words 1.",
      "plain: insertAfterBlock 1.",
      "Heading2: Words 2.",
    ],
  ),
  BATCH_STYLES_BY_THE_JOIN_IT_READ: listsDiffer(
    [
      "Heading2: Words 0.",
      "Heading2: insertAfterBlock 0.",
      "plain: insertBeforeBlock 1.",
      "plain: ",
      "Heading2: Words 2.",
    ],
    [
      "Heading2: Words 0.",
      "Heading2: insertAfterBlock 0.",
      "Heading2: insertBeforeBlock 1.",
      "plain: ",
      "Heading2: Words 2.",
    ],
  ),
};

/** The engines each finding reproduces on. */
export const FINDING_ENGINES = {
  MARKDOWN_DROPS_TEXT_BOX: ["canonical"],
  COMPARE_REDLINE_FLATTENS_INSERTED_INLINES: ["canonical"],
  BATCH_PLACES_BEFORE_THE_JOINS_NEW_END: ["canonical"],
  BATCH_STYLES_BY_THE_JOIN_IT_READ: ["canonical"],
} as const satisfies Record<Finding, readonly ReviewerEngine[]>;

const isFinding = (name: string): name is Finding =>
  Object.hasOwn(FINDINGS, name);

/**
 * The recorded finding a generated flow's failure on `engine` reproduces:
 * one whose symptom the failure has. A generated flow pins no finding, so
 * its fuzz runner reports such a failure as that finding instead of filing
 * it as a new or recurring failure. Checked-in flows that reproduce a
 * finding stay in KNOWN_FAILING_CHECKED_IN_FLOWS, which notices one that
 * stops reproducing.
 */
export const recordedFindingOf = (
  failure: unknown,
  engine: ReviewerEngine,
): Finding | undefined => {
  for (const [finding, engines] of Object.entries(FINDING_ENGINES)) {
    if (!isFinding(finding)) continue;
    if (!engines.some((each) => each === engine)) continue;
    if (matchesFailureSymptom(finding, FINDING_SYMPTOMS[finding], failure))
      return finding;
  }
  return undefined;
};

/**
 * Log a generated flow's failure as the recorded finding it reproduces. The
 * line is not a failure marker, so the fuzz reporters file nothing for it.
 */
export const logRecordedFinding = (
  finding: Finding,
  failure: { test: string; seed: number; repro: string },
): void => {
  const { seed, repro } = failure;
  console.warn(
    `FOLIO_RECORDED_FINDING ${JSON.stringify({ finding, test: failure.test, seed, repro })}`,
  );
};

/**
 * Checked-in flow files (scenarios/flow-corpus.test.ts) that reproduce a
 * finding; they run as expected failures there.
 */
export const KNOWN_FAILING_CHECKED_IN_FLOWS: Readonly<Record<string, Finding>> =
  {};

/**
 * Checked-in flow files with steps that apply nothing (support/fuzz.ts
 * `vacuousSteps`), and those steps; each replays exactly this vacuous until
 * its steps are re-pinned, when its entry goes. A pinned fixture block id is
 * a paragraph id minted from a hash of the fixture's document.xml, so a
 * change to how the fixture serializes detaches every flow on it.
 */
export const VACUOUS_CHECKED_IN_FLOWS: Readonly<
  Record<string, readonly number[]>
> = {
  // This recorded request is refused; the final numbering edit is the
  // reader disagreement this flow guards.
  "1770-tracked-list-reader-agreement.json": [1],
  // The rewrite of an inserted paragraph another author deleted is refused
  // (pendingDeletion): the refusal, not a joined paragraph, is what it guards.
  "issue-1757-rewrite-of-inserted-paragraph-deleted-by-another.json": [4],
  // The suggested table after an emptied paragraph a pending join runs
  // through is refused (pendingParagraphMarkDeletion): the refusal, and the
  // comment keeping its joined words, is what it guards.
  "issue-1842-b6ff5169a8ac7e53.json": [3],
  // The recorded reply step finds no unresolved comment; the later list edits
  // and rejection are the behavior this flow guards.
  "issue-1770-list-review-sequence.json": [4],
  // The separate patch intentionally refuses pendingParagraphMarkDeletion;
  // known-issues.test.ts asserts the refusal and unchanged document explicitly.
  "restyle-paragraph-pending-deletion.json": [1],
  // Renumbering the preceding mark after terminal deletion has the same refusal.
  "renumber-after-terminal-delete.json": [1],
  // The recorded last batch is atomic and refused; the heading the earlier
  // tracked split-and-delete keeps, accepted as directly, is what it guards.
  "issue-1350-d80a95b0a90f4835.json": [6],
  // The recorded seed now draws atomic=true; the overlapping split refuses
  // the whole batch. known-issues.test.ts checks atomic and non-atomic intent.
  "delete-split-and-merge.json": [0],
  // The atomic opening merges are refused (the second takes over the first's
  // property change); the later batch beside them is what it guards.
  "issue-1356-9d2ba4fb6c7a7388.json": [0],
  // The original recorded flow starts by accepting a change before any exists.
  "tracked-final-retirement-spacing.json": [0],
  // These three recorded accept-one steps have no pending suggestion to accept.
  "long-saved-xml-unicode-split.json": [1, 11, 18],
  // Recorded from the fuzzer: after the first batch is resolved, the single
  // accept and comment reply find nothing to act on; the table batch at the
  // end is what the flow guards.
  "suggested-table-row-beside-replaced-paragraph.json": [6, 7],
};

/**
 * requested-outcome.test.ts collisions (fixture / mode / collision) that
 * reach a finding; they run as expected failures there.
 */
export const KNOWN_FAILING_COLLISIONS: readonly {
  fixture: string;
  mode: string;
  collision: string;
  finding: Finding;
  symptom: RegExp;
}[] = [];

/** requested-outcome.test.ts follow-up edits of pending changes that reach a finding. */
export const KNOWN_FAILING_FOLLOW_UPS: readonly {
  followUp: string;
  mode: string;
  finding: Finding;
  symptom: RegExp;
}[] = [];

/**
 * Run an expected failure's body and judge it. A failure with the finding's
 * symptom is the known one: the failure markers it logged are dropped, so the
 * fuzz reporters do not file a finding this file already tracks. Any other
 * failure is a regression and keeps its markers.
 */
export const settleExpectedFailure = async (
  issue: OpenIssue | Finding,
  name: string,
  symptom: FailureSymptom,
  body: () => Promise<void> | void,
): Promise<void> => {
  const { failed, failure, release } = await holdFailureMarkers(body);
  if (!failed) {
    assert.fail(
      `${describeKnown(issue)} no longer reproduces: "${name}" passes. ` +
        "Make it a plain scenario and drop the entry from support/known-issues.ts.",
    );
  }
  if (!matchesFailureSymptom(issue, symptom, failure)) {
    // It fails, but not the way the issue does: a real regression.
    release();
    throw failure;
  }
};

export const expectedFailure = (
  issue: OpenIssue | Finding,
  name: string,
  symptom: FailureSymptom,
  body: () => Promise<void> | void,
): void => {
  const tag = typeof issue === "number" ? `#${issue}` : issue;
  test(`${name} [expected failure: ${tag}]`, () =>
    settleExpectedFailure(issue, name, symptom, body));
};
