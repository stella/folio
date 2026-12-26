/**
 * Scenarios that reproduce an open issue run as expected failures: each must
 * still fail, with an error matching the issue's symptom. When the fix lands
 * the scenario passes, the expected failure fails ("no longer reproduces"),
 * and the marker is removed so the scenario guards the fix from then on.
 */

import assert from "node:assert/strict";
import { test } from "node:test";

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

export const FINDING_SYMPTOMS: Record<Finding, FailureSymptom> = {
  MARKDOWN_DROPS_TEXT_BOX: /docxToMarkdown writes no text-box paragraph/u,
  COMPARE_REDLINE_FLATTENS_INSERTED_INLINES:
    /redline accepted: main: text .*expected "[^"]*⟦(?:H|S|F:[A-Z]+)⟧/u,
};

/** The engines each finding reproduces on. */
export const FINDING_ENGINES = {
  MARKDOWN_DROPS_TEXT_BOX: ["canonical"],
  COMPARE_REDLINE_FLATTENS_INSERTED_INLINES: ["canonical"],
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
  // Step 14 is refused for the paragraph a merge listed before it removed
  // (missingBlock).
  "long-saved-xml-unicode-split.json": [1, 11, 14, 18],
  "long-saved-xml-unicode-split-not-atomic.json": [1, 11, 18],
  // Recorded from the fuzzer: after the first batch is resolved, the single
  // accept and comment reply find nothing to act on; the table batch at the
  // end is what the flow guards.
  "suggested-table-row-beside-replaced-paragraph.json": [6, 7],
  // The recorded atomic table batch is refused whole for an alignment edit
  // that changes nothing. The direct and accepted tracked replays compared
  // after each step leave that edit out, so there both tables land and the
  // last step deletes the paragraph between them.
  "issue-4630-pending-deletion-before-table.json": [1],
  // Atomic batches recorded before a batch gave what separate calls give, now
  // refused whole for the operation a separate call refuses too. Each has a
  // form beside it that applies (`*-not-atomic.json`).
  // The comment names words the replacement before it removed (removedContent).
  "issue-1350-replace-over-deleted-commented-text.json": [0],
  "issue-1842-comment-on-split-note-tail.json": [0],
  "issue-3510-b7cce28fa47e0dae.json": [0],
  // A table goes after a story's last paragraph, whose deletion left its
  // properties pending (pendingParagraphPropertyChange). The next step names
  // what the refused batch would have added.
  "issue-1817-insert-beside-a-join-into-a-deleted-list-item.json": [0, 1],
  // The first step adds one block more than when this was recorded, so the
  // second names another paragraph.
  "suggested-endnote-list-deletion-authored-formatting-4510.json": [1],
  // Not atomic: the same refusal leaves one paragraph fewer, so the last step
  // finds other words. `issue-1762-reject-deletion-inside-one-inserted-paragraph.json`
  // adds that paragraph alone, and acts in every step.
  "issue-1762-reject-deletion-inside-an-inserted-paragraph.json": [7],
  // The paragraph's deletion, or its join, is pending already (noopOperation).
  "issue-4050-emptied-survivor-gap.json": [1],
  "issue-4121-no-separator-with-nothing-after.json": [1],
  // Properties of a paragraph the batch deleted (pendingParagraphMarkDeletion).
  "issue-4430-moved-insertion-ordered-at-target.json": [0],
  // Atomic batches of #4619 and #4463 refused whole because one operation
  // cannot apply after the ones listed before it, as no separate call could.
  // Each has the same flow beside it without `atomic` (`*-not-atomic.json`),
  // where the others apply.
  // A block after the last paragraph, whose properties the batch has changed
  // as a pending change (pendingParagraphPropertyChange).
  "issue-4619-093c13f93f8dbada.json": [0],
  "issue-4619-247f34cfd0e984a2.json": [0],
  "issue-4619-ba47d067a061ee5d.json": [0],
  // Step 2 of 4b95e0c1e96f29f6 asks for the numbering the paragraph has, and
  // step 3 of fa13a3365b2d9e9a names words that have changed; neither applies
  // without `atomic` either.
  "issue-4619-4b95e0c1e96f29f6.json": [2, 6],
  "issue-4619-4b95e0c1e96f29f6-not-atomic.json": [2],
  "issue-4619-e574644e1c4d3005.json": [4],
  "issue-4619-fa13a3365b2d9e9a.json": [3],
  "issue-4619-fa13a3365b2d9e9a-not-atomic.json": [3],
  // Step 0 replaces a paragraph that is refused alone too, and step 4 clears
  // an alignment the paragraph does not have.
  "issue-4619-24910e19846ffeba.json": [0, 4],
  // A property change on a paragraph the batch has as a pending join
  // (pendingParagraphPropertyChange).
  "issue-4619-0b52b6743527150e.json": [0],
  "issue-4619-721b5d5b99b08a73.json": [1],
  "issue-4619-8eaab276c6a912e1.json": [0],
  // A paragraph the author had pending as an insertion goes at once when
  // deleted, so no paragraph is left to start the list on (missingBlock).
  "issue-4619-76fb56d20098f5e3.json": [1],
  // The deletion of the last paragraph already takes the break the merge
  // asks for (noopOperation).
  "issue-4619-995bc2a6e6638a5e.json": [0],
  "merge-across-deleted-paragraph-into-inserted-table-4463.json": [0],
  // A table after a paragraph whose break is pending deletion
  // (pendingParagraphMarkDeletion).
  "issue-4619-d5a17a4c7cb1c5b7.json": [1],
  // The paragraph is pending deletion already (noopOperation).
  "issue-4619-f8213d9a6224283e.json": [3],
  // Recorded flows of #4619 with a step before the one they are kept for that
  // has nothing to do: words replaced by themselves, a change to reject where
  // none is pending, words or a place that have changed (staleRange), and a
  // list the document does not have (missingNumbering).
  "issue-4619-0475f6e8089ecfb0.json": [2],
  "issue-4619-2d29e0fcb1e84f38.json": [0],
  "issue-4619-41f9621e31781d57.json": [0],
  "issue-4619-85063a19893ccb03.json": [3],
  "issue-4619-cd43de80eebfc979.json": [2],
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
