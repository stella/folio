import { panic } from "better-result";
/**
 * Metamorphic relations over the seeded flows (support/fuzz.ts): two public
 * paths to what must be the same document, compared with each other rather
 * than with a predicted result. Readers and receipts can all agree on
 * something wrong; two independent paths rarely go wrong the same way.
 *
 * - `directTracked`: the flow's batches replayed on two fresh reviewers of
 *   the fixture, one in `direct` mode and one in `tracked-changes` mode; the
 *   tracked one with every change accepted reads as the direct one (both
 *   saved, reopened, and with the fixture's own changes accepted). The direct
 *   replay applies only what the tracked one applied; once direct refuses an
 *   operation tracked applied, the two documents part and the relation stops
 *   for the flow. A comment one of whose ends a pending deletion held when a
 *   later batch inserted content is no longer compared: directly that end
 *   had moved, so the insertion lies inside the comment in one replay only.
 *   Two stated differences are allowed: a body's last paragraph after a
 *   table pending deletion stays, empty, in the tracked replay
 *   (`finalAfterDeletedTable`); and where a batch puts blocks on both sides
 *   of a place, the tracked replay may read as the operations applied
 *   directly one at a time instead (`directInTurn`).
 * - `rejectAll`: the tracked replay, and a `suggested` one, with every change
 *   rejected read as the fixture with every change rejected.
 * - `acceptSuggested`: the `suggested` replay with every suggestion accepted
 *   (adopted, saved and accepted) reads as the direct replay, under the same
 *   terms as `directTracked`. The suggested replay must apply what tracked
 *   applied and name blocks that read as they do directly; once it does not,
 *   the relation stops for the flow.
 * - `saveIdempotent`: saving the reopened package gives the same package
 *   parts as the save it was opened from (`docProps/` is left out: it holds
 *   the save's own timestamps).
 * - `undo`: each batch applied to a copy of the document before it and
 *   undone through its receipt's undo handle leaves the copy as it was
 *   (blocks, comments and changes, ids and dates included).
 * - `batchSequential`: a batch leaves what its applied operations leave one
 *   at a time, in the order listed, except that an insertion after an anchor
 *   goes after what earlier operations of the batch inserted after it, where
 *   the anchor is the place it resolves to. A block id names the block as the
 *   operations before it left it; an offset read before the batch follows its
 *   text through them; an operation that cannot be mapped refuses the whole
 *   batch, naming its index and the reason, and nothing applies.
 *   Known gaps: the families in listed-order-families.ts, and operations it
 *   does not cover yet (rows, columns, cells, moves). A batch holding one must
 *   still equal its operations in the order `sequentialGroups` gives, and is
 *   recorded as tolerated under the family's name. Each batch is classified
 *   first (`classifyBatch`): disjoint targets, or dependent ones with the
 *   overlap named. A batch whose operations do not re-resolve one at a time
 *   is skipped with its class and the unmet precondition named.
 * - `readerStability`: after every save, the live reviewer and the reopened
 *   one give the same `getContent()`, bridge snapshot, `toMarkdown`,
 *   `getChanges()` and `getComments()`.
 *
 * FOLIO_SCENARIO_RELATIONS picks the relations (`all` by default, `none`, or
 * a comma-separated list); FOLIO_SCENARIO_RELATIONS_DEPTH=full checks every
 * batch and every step, where the default samples the heavy relations
 * (`directTracked` / `rejectAll` / `acceptSuggested` at the flow's end,
 * `batchSequential` on a seeded share of batches). The flow's own random
 * stream is never drawn from, so a seed replays the same flow with relations
 * on or off. FOLIO_SCENARIO_RELATIONS_ENFORCE says which failures throw:
 * unset, every relation but the reporting ones (`REPORTING_RELATIONS`);
 * `all`; `none` (every failure is recorded and printed only); or a
 * comma-separated list of reporting relations to enforce as well.
 *
 * Every eligible comparison lands in the relation ledger
 * (support/relation-ledger.ts) as checked, tolerated (equal only through a
 * stated tolerance), refused (an engine refusal ended it), skipped (a
 * precondition was not met, named) or failed. `relationSummary()` prints
 * it; the runner merges every process's ledger and writes it as JSON where
 * FOLIO_SCENARIO_RELATIONS_OUT names.
 */
import assert from "node:assert/strict";
import { inflateRawSync } from "node:zlib";

import { createReviewerBridge } from "@stll/folio-agents";
import { toMarkdown } from "@stll/folio-core/markdown";
import {
  createFolioAITextRangeHandle,
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioApplyDocumentOperationsOptions,
  type FolioApplyDocumentOperationsToStoryOptions,
  type FolioDocumentOperationBatchInput,
  type FolioDocumentOperationResult,
  type FolioDocumentStoryHandle,
} from "@stll/folio-core/server";

import {
  blanksGoingWhole,
  pendingJoinTargets,
  sequentialGroups,
} from "./batch-replay-order.ts";
import { openReviewer } from "./documents.ts";
import {
  projectCommentIdentities,
  projectContentPair,
  projectMarkdownIdentities,
  projectSnapshotIdentities,
} from "./identity.ts";
import { holdsPendingSuggestions } from "./invariants.ts";
import type { Finding } from "./known-issues.ts";
import {
  BESIDE_PENDING_FAMILY,
  editsBesidePending,
  knownRefusals,
  type ListedOrderDifference,
  listedOrderGap,
  listedOrderKindOf,
  sentInListedOrder,
} from "./listed-order-families.ts";
import { comparableMarkdown } from "./markdown-comparison.ts";
import type { Mode } from "./operations.ts";
import {
  intentResolutionScope,
  liveTextBoxParagraphIds,
  markDeletedIds,
  markInsertedIds,
  resolvedState,
  type Row,
  wordsDeletedIds,
} from "./oracle.ts";
import { createParagraphIdentityRemapping } from "./paragraph-identity.ts";
import { createRandom, type Random } from "./random.ts";
import {
  type Relation,
  RELATIONS,
  REPORTING_RELATIONS,
} from "./relation-contract.ts";
import {
  formatRelationLedger,
  type Outcome,
  outcomeCount,
  PROCESS_RELATION_LEDGER,
  recordExample,
  recordOutcome,
} from "./relation-ledger.ts";
import { assertReviewRoundTrip } from "./review-comparison.ts";
import { blocksOfStory } from "./targets.ts";
import { assertSavedPackageValid } from "./validity.ts";

type Reviewer = Awaited<ReturnType<typeof openReviewer>>;
type Batch = FolioDocumentOperationBatchInput;
type Result = ReturnType<Reviewer["applyDocumentOperations"]>;
type AnyOperation = { id: string; type: string } & Record<string, unknown>;
type Story = FolioDocumentStoryHandle;
const MAIN: Story = { type: "main" };

export { RELATIONS, type Relation } from "./relation-contract.ts";

const parseRelations = (value: string | undefined): ReadonlySet<Relation> => {
  if (value === undefined || value === "" || value === "all")
    return new Set(RELATIONS);
  if (value === "none") return new Set();
  const names = value
    .split(",")
    .map((name) => name.trim())
    .filter((name) => name.length > 0);
  for (const name of names) {
    if (!(RELATIONS as readonly string[]).includes(name)) {
      throw new Error(
        `FOLIO_SCENARIO_RELATIONS: unknown relation ${name} (known: ${RELATIONS.join(", ")})`,
      );
    }
  }
  return new Set(names as Relation[]);
};

export const ENABLED_RELATIONS = parseRelations(
  process.env["FOLIO_SCENARIO_RELATIONS"],
);
const FULL = process.env["FOLIO_SCENARIO_RELATIONS_DEPTH"] === "full";
/** The share of batches `batchSequential` checks when not `full`. */
const SEQUENTIAL_SHARE = 0.35;

const parseEnforced = (value: string | undefined): ReadonlySet<Relation> => {
  if (value === undefined || value === "")
    return new Set(
      RELATIONS.filter((relation) => !REPORTING_RELATIONS.has(relation)),
    );
  if (value === "all") return new Set(RELATIONS);
  if (value === "none") return new Set();
  const named = parseRelations(value);
  return new Set(
    RELATIONS.filter(
      (relation) => !REPORTING_RELATIONS.has(relation) || named.has(relation),
    ),
  );
};

/** Relations whose failures throw; the others are recorded and printed. */
export const ENFORCED_RELATIONS = parseEnforced(
  process.env["FOLIO_SCENARIO_RELATIONS_ENFORCE"],
);

// ---------------------------------------------------------------------------
// The ledger (support/relation-ledger.ts)
// ---------------------------------------------------------------------------

const LEDGER = PROCESS_RELATION_LEDGER;
for (const relation of RELATIONS) {
  LEDGER.relations[relation].enabled = ENABLED_RELATIONS.has(relation);
  LEDGER.relations[relation].enforced =
    ENABLED_RELATIONS.has(relation) && ENFORCED_RELATIONS.has(relation);
}

/**
 * How often `relation` compared (checked or tolerated). Snapshot before a
 * probe so earlier flows cannot satisfy its execution assertion.
 */
export const relationCheckCount = (relation: Relation): number =>
  outcomeCount(LEDGER.relations[relation], "checked") +
  outcomeCount(LEDGER.relations[relation], "tolerated");
/** How often `relation` ended with `outcome`, over every reason. */
export const relationOutcomeCount = (
  relation: Relation,
  outcome: Outcome,
): number => outcomeCount(LEDGER.relations[relation], outcome);
const record = (relation: Relation, outcome: Outcome, reason: string): void =>
  recordOutcome(LEDGER, relation, outcome, reason);
const checked = (relation: Relation, detail = "equal"): void =>
  record(relation, "checked", detail);
const skipped = (relation: Relation, precondition: string): void =>
  record(relation, "skipped", precondition);
const refused = (relation: Relation, what: string): void =>
  record(relation, "refused", what);
/** A pass that needed `tolerances`; with none, a plain pass. */
const passed = (relation: Relation, tolerances: readonly string[]): void => {
  if (tolerances.length === 0) checked(relation);
  else record(relation, "tolerated", tolerances.join(" + "));
};

/** The process's ledger as a table: eligible, then each outcome and its reasons. */
export const relationSummary = (): string => formatRelationLedger(LEDGER);

// ---------------------------------------------------------------------------
// Views
// ---------------------------------------------------------------------------

const save = async (reviewer: Reviewer): Promise<Uint8Array> => {
  const bytes = new Uint8Array(await reviewer.toBuffer());
  await assertSavedPackageValid(bytes, "Metamorphic");
  return bytes;
};

/** What a reader sees of a block, ids aside: a new block's id is the allocator's choice. */
export const blockView = (
  row: Row & { statedNumbering?: Record<string, unknown> },
) => {
  const table = row.table && {
    tableIndex: row.table.tableIndex,
    rowIndex: row.table.rowIndex,
    cellIndex: row.table.cellIndex,
    gridColumnIndex: row.table.gridColumnIndex,
    columnSpan: row.table.columnSpan,
    rowSpan: row.table.rowSpan,
  };
  const shared = {
    kind: row.kind,
    text: row.text,
    styleId: row.styleId,
    headingLevel: row.headingLevel,
    displayLabel: row.displayLabel,
    table,
  };
  if (row.kind === "diagnostic") return shared;
  if (row.statedNumbering === undefined) {
    throw new Error(`Reader row ${row.id} is missing statedNumbering`);
  }
  if (row.listReference === undefined) {
    return { ...shared, statedNumbering: row.statedNumbering };
  }
  return {
    ...shared,
    statedNumbering: row.statedNumbering,
    listReference: row.listReference,
  };
};

export type Comment = { text: string; anchor: string };
/** Comments by text and anchor; the order two comments on one range come in is not compared. */
export const commentView = (comments: readonly Comment[]): string[] =>
  comments.map(({ text, anchor }) => `${text} @ ${anchor}`).sort();

export const settledView = (state: {
  rows: readonly Row[];
  comments: readonly Comment[];
}) => ({
  blocks: state.rows.map(blockView),
  comments: commentView(state.comments),
});

/**
 * What a settled view holds and which changes are pending, whatever the order.
 * A label says only where its block stands; a table and a started list are
 * named by the blocks they hold, so which blocks share one still counts. A
 * comment and a pending change name their story and paragraph.
 */
const contentsView = (
  { blocks, comments }: ReturnType<typeof settledView>,
  reviewer: Reviewer,
): string[] => {
  const own = (block: (typeof blocks)[number]) =>
    JSON.stringify(block, (key, value: unknown) => {
      if (key === "displayLabel" || key === "tableIndex") return undefined;
      return key === "numId" && typeof value === "number" && value < 0
        ? "started"
        : value;
    });
  const tables = new Map<number, string[]>();
  const startedLists = new Map<number, string[]>();
  for (const block of blocks) {
    if (block.table !== undefined)
      tables.set(block.table.tableIndex, [
        ...(tables.get(block.table.tableIndex) ?? []),
        own(block),
      ]);
    const started = new Set<number>();
    JSON.stringify(block, (key, value: unknown) => {
      if (key === "numId" && typeof value === "number" && value < 0)
        started.add(value);
      return value;
    });
    for (const numId of started)
      startedLists.set(numId, [...(startedLists.get(numId) ?? []), own(block)]);
  }
  const namedBy = (members: readonly string[] = []) =>
    JSON.stringify(members.toSorted());
  const placeless = (key: string, value: unknown): unknown => {
    if (key === "displayLabel") return undefined;
    if (key === "tableIndex" && typeof value === "number")
      return `table ${namedBy(tables.get(value))}`;
    return key === "numId" && typeof value === "number" && value < 0
      ? `started ${namedBy(startedLists.get(value))}`
      : value;
  };
  // Numbering is left out: a list's number is the allocator's choice.
  const paragraphsIn = (story: Story) => {
    const rows = rowsOf(reviewer, story);
    const bare = (row: Row) =>
      JSON.stringify([
        row.kind,
        row.styleId,
        row.headingLevel,
        row.text,
        row.table && [row.table.rowIndex, row.table.cellIndex],
      ]);
    const tableRows = new Map<number, string[]>();
    for (const row of rows)
      if (row.table !== undefined)
        tableRows.set(row.table.tableIndex, [
          ...(tableRows.get(row.table.tableIndex) ?? []),
          bare(row),
        ]);
    return new Map(
      rows.map((row) => [
        row.id,
        JSON.stringify([
          bare(row),
          row.table && namedBy(tableRows.get(row.table.tableIndex)),
        ]),
      ]),
    );
  };
  const paragraphs = new Map<string, Map<string, string>>();
  const paragraphOf = (story: Story, blockId: string | null) => {
    if (blockId === null) return null;
    const key = JSON.stringify(story);
    const rows = paragraphs.get(key) ?? paragraphsIn(story);
    paragraphs.set(key, rows);
    return rows.get(blockId) ?? `unread ${blockId}`;
  };
  return [
    ...blocks.map((block) => `block ${JSON.stringify(block, placeless)}`),
    ...comments.map((comment) => `comment ${comment}`),
    ...reviewer
      .getComments()
      .map(
        ({ author, text, anchoredText, blockId, story, replies, done }) =>
          `comment in ${JSON.stringify([author, text, anchoredText, story, story === null ? null : paragraphOf(story, blockId), done, replies.map((reply) => [reply.author, reply.text])])}`,
      ),
    ...reviewer
      .getChanges()
      .map(
        ({ type, author, text, blockId }) =>
          `pending ${JSON.stringify([type, author, text, paragraphOf(MAIN, blockId)])}`,
      ),
  ].sort();
};

/** What only one of two contents holds, each as often as it is missing. */
const contentDifferences = (
  batch: readonly string[],
  inTurn: readonly string[],
): string[] => {
  const without = (held: readonly string[], other: readonly string[]) => {
    const left = [...other];
    return held.filter((item) => {
      const at = left.indexOf(item);
      if (at >= 0) left.splice(at, 1);
      return at < 0;
    });
  };
  return [
    ...without(batch, inTurn).map((item) => `only in the batch: ${item}`),
    ...without(inTurn, batch).map((item) => `only one at a time: ${item}`),
  ];
};

/** `bytes` with every change resolved one way, saved and reopened. */
const resolvedView = async (
  bytes: Uint8Array,
  resolution: "accept" | "reject",
  story: Story = MAIN,
) =>
  settledView(
    await resolvedState({
      bytes,
      resolution,
      scope: { type: "document", story },
    }),
  );

const rowsOf = (reviewer: Reviewer, story: Story = MAIN): Row[] =>
  blocksOfStory(reviewer, story) as unknown as Row[];
const commentsOf = (reviewer: Reviewer): Comment[] =>
  reviewer.getComments().map((comment) => ({
    text: comment.text,
    anchor: comment.anchoredText ?? "",
  }));

/** Everything the reviewer exposes, exactly, for an undo to restore. */
const exactState = (reviewer: Reviewer): string =>
  JSON.stringify({
    content: reviewer.getContent(),
    stories: reviewer.listStories().map(({ handle }) => ({
      handle,
      snapshot: reviewer.snapshotStory(handle),
    })),
    comments: reviewer.getComments(),
    changes: reviewer.getChanges(),
    notes: reviewer.getNotesAsText(),
  });

/** `:<type>` for an entry with a string `type` (a change, a block), else nothing. */
const typeTag = (value: unknown): string => {
  const type =
    typeof value === "object" && value !== null
      ? (value as { type?: unknown }).type
      : undefined;
  return typeof type === "string" ? `:${type}` : "";
};

/**
 * Every path where `a` and `b` differ (at most `limit`), as `path: a → b`.
 * An array entry with a `type` shows it in the path (`[2:insertion].text`),
 * so which kind of change differs is part of the failure's fingerprint.
 */
export const differences = (
  a: unknown,
  b: unknown,
  path = "",
  limit = 6,
): string[] => {
  const out: string[] = [];
  const walk = (x: unknown, y: unknown, at: string): void => {
    if (out.length >= limit || Object.is(x, y)) return;
    if (
      typeof x === "object" &&
      x !== null &&
      typeof y === "object" &&
      y !== null
    ) {
      const keys = [...new Set([...Object.keys(x), ...Object.keys(y)])];
      for (const key of keys) {
        const left = (x as Record<string, unknown>)[key];
        const right = (y as Record<string, unknown>)[key];
        const step = Array.isArray(x)
          ? `[${key}${typeTag(left) || typeTag(right)}]`
          : `.${key}`;
        walk(left, right, `${at}${step}`);
      }
      return;
    }
    if (typeof x === "string" && typeof y === "string") {
      // Long texts: from just before where they part.
      let from = 0;
      while (from < x.length && x[from] === y[from]) from += 1;
      const start = Math.max(0, from - 60);
      const cut = (text: string) =>
        `${start > 0 ? "…" : ""}${JSON.stringify(text.slice(start, from + 140))}`;
      out.push(`${at || "(root)"}: ${cut(x)} → ${cut(y)}`);
      return;
    }
    const show = (value: unknown) => {
      const text = JSON.stringify(value) ?? String(value);
      return text.length > 200 ? `${text.slice(0, 200)}…` : text;
    };
    out.push(`${at || "(root)"}: ${show(x)} → ${show(y)}`);
  };
  walk(a, b, path);
  return out;
};

/** Throw `message` with where `actual` differs from `expected`, if it does. */
const assertSame = (
  actual: unknown,
  expected: unknown,
  message: string,
): void => {
  const found = differences(expected, actual);
  if (found.length > 0)
    throw new Error(`${message}:\n    ${found.join("\n    ")}`);
};

// ---------------------------------------------------------------------------
// Tolerances
// ---------------------------------------------------------------------------

/**
 * A difference a relation lets through because an open finding causes it.
 * Each is keyed by its `FINDINGS` entry (support/known-issues.ts), whose
 * minimal repro runs as an expected failure: when a fix lands, that expected
 * failure fails, the entry comes out of `FINDINGS`, and the tolerance stops
 * compiling until it is deleted in the same change.
 */
export type ToleranceName = {
  finding: Finding;
  /** What the tolerance leaves out of the comparison. */
  what: string;
};
export type Tolerance<T> = { name: ToleranceName; apply: (value: T) => T };

/** A tolerance's name in the relation ledger. */
const toleranceLabel = ({ finding, what }: ToleranceName): string =>
  `${finding}: ${what}`;

/**
 * Where `a` and `b` differ once `tolerances` are applied to both, and the
 * tolerances a pair they reconcile needed (every one of them when no single
 * one is needed on its own): the ledger counts that pass as tolerated.
 */
export const tolerantDifferences = <T>(
  a: T,
  b: T,
  tolerances: readonly Tolerance<T>[],
): { found: string[]; needed: string[] } => {
  const through = (value: T, list: readonly Tolerance<T>[]): T => {
    let current = value;
    for (const tolerance of list) current = tolerance.apply(current);
    return current;
  };
  const found = differences(through(a, tolerances), through(b, tolerances));
  if (found.length > 0 || differences(a, b).length === 0)
    return { found, needed: [] };
  const needed = tolerances.filter((tolerance) => {
    const rest = tolerances.filter((other) => other !== tolerance);
    return differences(through(a, rest), through(b, rest)).length > 0;
  });
  return {
    found,
    needed: (needed.length > 0 ? needed : tolerances).map(({ name }) =>
      toleranceLabel(name),
    ),
  };
};

type BlocksView = { blocks: readonly { text: string; table?: unknown }[] };

/**
 * Markdown as a save must keep it: revision ids are renumbered on save, and
 * two adjacent runs with the same emphasis, which a save joins, read as one
 * run. Neither is a finding: the package says the same either way.
 */
// ---------------------------------------------------------------------------
// Package parts
// ---------------------------------------------------------------------------

const decoder = new TextDecoder();

/** The text parts of a package, by name (a minimal ZIP reader: stored or deflated entries). */
export const packageParts = (bytes: Uint8Array): Map<string, string> => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (end >= 0 && view.getUint32(end, true) !== 0x06_05_4b_50) end -= 1;
  if (end < 0) throw new Error("not a ZIP package");
  const count = view.getUint16(end + 10, true);
  let offset = view.getUint32(end + 16, true);
  const parts = new Map<string, string>();
  for (let index = 0; index < count; index += 1) {
    const method = view.getUint16(offset + 10, true);
    const size = view.getUint32(offset + 20, true);
    const nameLength = view.getUint16(offset + 28, true);
    const extraLength = view.getUint16(offset + 30, true);
    const commentLength = view.getUint16(offset + 32, true);
    const local = view.getUint32(offset + 42, true);
    const name = decoder.decode(
      bytes.subarray(offset + 46, offset + 46 + nameLength),
    );
    const start =
      local +
      30 +
      view.getUint16(local + 26, true) +
      view.getUint16(local + 28, true);
    const data = bytes.subarray(start, start + size);
    if (/\.(?:xml|rels)$/u.test(name)) {
      parts.set(
        name,
        decoder.decode(method === 0 ? data : inflateRawSync(data)),
      );
    } else {
      parts.set(name, `<${String(size)} bytes, method ${String(method)}>`);
    }
    offset += 46 + nameLength + extraLength + commentLength;
  }
  return parts;
};

/** Parts a save may legitimately change on every save: the timestamps in `docProps/`. */
export const VOLATILE_PART = /^docProps\//u;

/** Where two packages' parts differ, or null. */
export const partDifference = (
  left: Uint8Array,
  right: Uint8Array,
): string | null => {
  const a = packageParts(left);
  const b = packageParts(right);
  const names = [...new Set([...a.keys(), ...b.keys()])]
    .filter((name) => !VOLATILE_PART.test(name))
    .sort();
  for (const name of names) {
    const x = a.get(name);
    const y = b.get(name);
    if (x === y) continue;
    if (x === undefined || y === undefined) {
      return `${name} is ${x === undefined ? "missing from the first" : "missing from the second"} save`;
    }
    let at = 0;
    while (at < x.length && x[at] === y[at]) at += 1;
    const around = (text: string) =>
      JSON.stringify(text.slice(Math.max(0, at - 80), at + 120));
    return `${name} differs at ${String(at)}:\n    first:  ${around(x)}\n    second: ${around(y)}`;
  }
  return null;
};

// ---------------------------------------------------------------------------
// Batch ≡ one at a time
// ---------------------------------------------------------------------------

const RANGED = new Set(["replaceRange", "formatRange", "commentOnRange"]);

type Handle = { blockId: string; startOffset: number; endOffset: number };
const handleOf = (operation: AnyOperation): Handle | null =>
  RANGED.has(operation.type) ? (operation["range"] as Handle) : null;
const blockIdOf = (operation: AnyOperation): string =>
  handleOf(operation)?.blockId ?? String(operation["blockId"]);

/**
 * Where an offset of `before` stands in `after`, when the edit between them
 * lies wholly on one side of `[start, end)`; null when it touches the span.
 */
const rebase = (
  before: string,
  after: string,
  start: number,
  end: number,
): number | null => {
  if (before === after) return 0;
  // Text a join put in front can start with the same words as the block's own.
  if (after.endsWith(before) && !after.startsWith(before))
    return after.length - before.length;
  let prefix = 0;
  const limit = Math.min(before.length, after.length);
  while (prefix < limit && before[prefix] === after[prefix]) prefix += 1;
  let suffix = 0;
  while (
    suffix < limit - prefix &&
    before[before.length - 1 - suffix] === after[after.length - 1 - suffix]
  ) {
    suffix += 1;
  }
  if (end <= prefix) return 0;
  if (start >= before.length - suffix) return after.length - before.length;
  return null;
};

/**
 * `operation`, made against `preRows`, restated against `rows`: the same
 * block, the same words. Null when what it names is no longer there.
 */
type RestateOptions = {
  operation: AnyOperation;
  preRows: readonly Row[];
  rows: readonly Row[];
  contentHashOf: (blockId: string) => string | undefined;
  paragraphIdentities?: ReturnType<typeof createParagraphIdentityRemapping>;
};
export const restate = ({
  operation,
  preRows,
  rows,
  contentHashOf,
  paragraphIdentities,
}: RestateOptions): AnyOperation | null => {
  const originalBlockId = blockIdOf(operation);
  const liveIds = new Set(rows.map(({ id }) => id));
  const blockId =
    paragraphIdentities?.resolve(originalBlockId, liveIds) ?? originalBlockId;
  const pre = preRows.find((row) => row.id === originalBlockId);
  const now = rows.find((row) => row.id === blockId);
  if (!pre || !now) return null;
  // Equal paragraphs leave the same prefix and suffix when joined.
  // The join receipt disambiguates which copy the offset belongs to.
  const shiftFor = (start: number, end: number) => {
    if (
      paragraphIdentities !== undefined &&
      pre.text !== "" &&
      now.text.length > pre.text.length &&
      now.text.startsWith(pre.text) &&
      now.text.endsWith(pre.text)
    ) {
      const previous = preRows[preRows.indexOf(pre) - 1];
      if (
        previous !== undefined &&
        paragraphIdentities.resolve(previous.id, liveIds) === blockId
      )
        return now.text.length - pre.text.length;
    }
    return rebase(pre.text, now.text, start, end);
  };
  const restated: AnyOperation = { ...operation };
  if (operation["blockId"] !== undefined) restated["blockId"] = blockId;
  const precondition = operation["precondition"] as
    { blockContentHash?: string } | undefined;
  // A table after a paragraph follows any blocks already put into
  // that gap from the other side. The original table still bounds it.
  if (
    operation.type === "insertTable" &&
    operation["position"] !== "before" &&
    pre.table === undefined &&
    precondition === undefined
  ) {
    const next = preRows[preRows.indexOf(pre) + 1];
    if (next?.table !== undefined) {
      const after = rows.indexOf(now) + 1;
      const end = rows.findIndex(({ id }) => id === next.id);
      if (
        end > after &&
        rows
          .slice(after, end)
          .every((row) => !preRows.some(({ id }) => id === row.id))
      ) {
        restated["position"] = "before";
        restated["blockId"] = next.id;
      }
    }
  }
  if (precondition?.blockContentHash !== undefined) {
    // What a caller re-reading the document would send: the block's hash now.
    restated["precondition"] = {
      ...precondition,
      blockContentHash: contentHashOf(blockId),
    };
  }
  // A batch resolves find against the document as read, before any edit.
  // A merge may append another occurrence; re-searching then changes the
  // operation's meaning (or refuses it as ambiguous). Replay its original span.
  let handle = handleOf(operation);
  if (operation.type === "replaceInBlock") {
    const find = String(operation["find"]);
    const startOffset = pre.text.indexOf(find);
    if (
      !find ||
      startOffset < 0 ||
      pre.text.indexOf(find, startOffset + 1) >= 0
    )
      return null;
    handle = { blockId, startOffset, endOffset: startOffset + find.length };
  }
  if (operation.type === "replaceBlock" && now.text !== pre.text) {
    if (
      operation["styleId"] !== undefined ||
      operation["preserveFormatting"] === false
    ) {
      return null;
    }
    const shift = shiftFor(0, pre.text.length);
    if (shift === null) return null;
    const range = createFolioAITextRangeHandle({
      blockId,
      text: now.text,
      startOffset: shift,
      endOffset: pre.text.length + shift,
    });
    if (
      !range ||
      now.text.slice(range.startOffset, range.endOffset) !== pre.text
    )
      return null;
    const {
      type: _type,
      blockId: _blockId,
      text: replace,
      ...metadata
    } = restated;
    return {
      ...metadata,
      id: operation.id,
      type: "replaceRange",
      range,
      replace,
    };
  }
  if (handle) {
    const shift = shiftFor(handle.startOffset, handle.endOffset);
    if (shift === null) return null;
    const range = createFolioAITextRangeHandle({
      blockId,
      text: now.text,
      startOffset: handle.startOffset + shift,
      endOffset: handle.endOffset + shift,
    });
    if (
      !range ||
      now.text.slice(range.startOffset, range.endOffset) !==
        pre.text.slice(handle.startOffset, handle.endOffset)
    ) {
      return null;
    }
    if (operation.type === "replaceInBlock") {
      const {
        type: _type,
        blockId: _blockId,
        find: _find,
        ...metadata
      } = restated;
      return { ...metadata, id: operation.id, type: "replaceRange", range };
    }
    restated["range"] = range;
  }
  if (operation.type === "splitBlock") {
    const offset = Number(operation["offset"]);
    const shift = shiftFor(offset, offset);
    if (shift === null) return null;
    restated["offset"] = offset + shift;
  }
  for (const key of ["find", "quote"]) {
    const value = operation[key];
    if (
      typeof value === "string" &&
      value.length > 0 &&
      !now.text.includes(value)
    )
      return null;
  }
  return restated;
};

const batchOf = (
  batch: Batch,
  mode: Mode,
  operations: readonly AnyOperation[],
): Batch => ({ ...batch, mode, operations }) as unknown as Batch;
const operationsOf = (batch: Batch): AnyOperation[] =>
  batch.operations as unknown as AnyOperation[];
const appliedIds = (result: Result): Set<string> =>
  new Set(result.applied.map(({ id }) => id));
const types = (operations: readonly AnyOperation[]): string =>
  operations.map((operation) => operation.type).join(", ");

/** The tables whose every paragraph with words has words pending deletion. */
const struckTableIndices = (
  rows: readonly Row[],
  wordsDeleted: ReadonlySet<string>,
): Set<number> => {
  const struck = new Set<number>();
  const standing = new Set<number>();
  for (const { id, text, table } of rows) {
    if (table === undefined) continue;
    if (wordsDeleted.has(id)) struck.add(table.tableIndex);
    else if (text !== "") standing.add(table.tableIndex);
  }
  return new Set([...struck].filter((index) => !standing.has(index)));
};

/** The list instances (`w:numId`) a row states or resolves to. */
const listIdsOf = (row: Row): number[] => [
  ...(row.listReference ? [row.listReference.numId] : []),
  ...(row.statedNumbering?.kind === "reference"
    ? [row.statedNumbering.numId]
    : []),
];

/** A started list's name: negative, so it never reads as a `w:numId`. */
const startedListName = (ordinal: number): number => -(ordinal + 1);

/**
 * `rows` with every list the edits started named by where it first appears
 * rather than by its `w:numId`. A batch mints against the numbering it
 * starts from; one at a time, each operation mints against what the ones
 * before it left, where a list whose last paragraph went is gone and its id
 * free again. The id is the allocator's choice; which paragraphs share a
 * list, and how it renders, is the outcome. An id a block from before the
 * edits still states as it did then is the document's own and stays.
 */
export type NameStartedListsOptions = {
  rows: readonly Row[];
  preRows: readonly Row[];
  paragraphIdentities: ReturnType<typeof createParagraphIdentityRemapping>;
};
export const nameStartedLists = ({
  rows,
  preRows,
  paragraphIdentities,
}: NameStartedListsOptions): Row[] => {
  const liveIds = new Set(rows.map(({ id }) => id));
  const before = new Map<string, number[]>();
  for (const row of preRows) {
    const id = paragraphIdentities.resolve(row.id, liveIds);
    const ids = before.get(id) ?? [];
    ids.push(...listIdsOf(row));
    before.set(id, ids);
  }
  const kept = new Set(
    rows.flatMap((row) =>
      listIdsOf(row).filter((numId) => before.get(row.id)?.includes(numId)),
    ),
  );
  const names = new Map<number, number>();
  const nameOf = (numId: number): number => {
    if (kept.has(numId)) return numId;
    const known = names.get(numId);
    if (known !== undefined) return known;
    const name = startedListName(names.size);
    names.set(numId, name);
    return name;
  };
  return rows.map((row) => ({
    ...row,
    ...(row.listReference && {
      listReference: {
        ...row.listReference,
        numId: nameOf(row.listReference.numId),
      },
    }),
    ...(row.statedNumbering?.kind === "reference" && {
      statedNumbering: {
        ...row.statedNumbering,
        numId: nameOf(row.statedNumbering.numId),
      },
    }),
  }));
};

type OutcomeViewOptions = {
  reviewer: Reviewer;
  mode: Mode;
  story: Story;
  /** The rows before the batch, whose list ids stay the document's own. */
  preRows: readonly Row[];
  paragraphIdentities: ReturnType<typeof createParagraphIdentityRemapping>;
};

/** What a batch left, as `batchSequential` compares it in `mode`: started lists by name. */
const outcomeView = async ({
  reviewer,
  mode,
  story,
  preRows,
  paragraphIdentities,
}: OutcomeViewOptions) => {
  const view = (state: {
    rows: readonly Row[];
    comments: readonly Comment[];
  }) =>
    settledView({
      rows: nameStartedLists({
        rows: state.rows,
        preRows,
        paragraphIdentities,
      }),
      comments: state.comments,
    });
  if (mode === "suggested")
    return view({
      rows: rowsOf(reviewer, story),
      comments: commentsOf(reviewer),
    });
  const bytes = await save(reviewer);
  if (mode !== "direct")
    return view(
      await resolvedState({
        bytes,
        resolution: "accept",
        scope: intentResolutionScope(story),
      }),
    );
  const reopened = await openReviewer(bytes);
  return view({
    rows: rowsOf(reopened, story),
    comments: commentsOf(reopened),
  });
};

/** The list instances `reviewer`'s document defines, those only its paragraphs define included. */
const definedListIds = (reviewer: Reviewer): ReadonlySet<number> =>
  new Set(reviewer.readNumberingDefinitions().map(({ numId }) => numId));

/** The list instance a numbering request names, if it names one. */
const referencedListIds = (numbering: unknown): number[] =>
  typeof numbering === "object" &&
  numbering !== null &&
  "kind" in numbering &&
  numbering.kind === "reference" &&
  "numId" in numbering &&
  typeof numbering.numId === "number"
    ? [numbering.numId]
    : [];

const propertiesListIds = (properties: unknown): number[] =>
  typeof properties === "object" &&
  properties !== null &&
  "numbering" in properties
    ? referencedListIds(properties.numbering)
    : [];

/** Every list instance an operation names by id. */
const statedListIds = (operation: AnyOperation): number[] => [
  ...referencedListIds(operation["numbering"]),
  ...propertiesListIds(operation["properties"]),
  ...propertiesListIds(operation["firstParagraphProperties"]),
  ...propertiesListIds(operation["secondParagraphProperties"]),
  ...propertiesListIds(operation["mergedParagraphProperties"]),
];

/** Operations laid over a whole table: every cell of it is their target. */
const TABLE_OPERATIONS: ReadonlySet<string> = new Set([
  "insertTableRow",
  "insertTableColumn",
  "deleteTableRow",
  "deleteTable",
]);

/**
 * Operations that change which blocks stand where: what they do reaches the
 * gap beside their block, so they meet an operation on a neighbour.
 */
const STRUCTURAL_OPERATIONS: ReadonlySet<string> = new Set([
  "insertAfterBlock",
  "insertBeforeBlock",
  "insertTable",
  "insertSignatureTable",
  "deleteBlock",
  "mergeBlockWithNext",
  ...TABLE_OPERATIONS,
]);

/** The class `classifyBatch` gives: `disjoint`, or `dependent (<the overlap>)`. */
export type BatchClass =
  | "disjoint"
  | "dependent (two operations name one block)"
  | "dependent (two operations name one table)"
  | "dependent (a merge pulls in another operation's block)"
  | "dependent (a structural operation borders another operation's block)";

/**
 * How a batch's applied operations meet among `preRows` (the rows before the
 * batch). Disjoint: each names its own blocks (a merge its block and the
 * next one, a table operation every cell of its table), and none of them
 * stands beside a block a structural operation (an insertion, deletion,
 * merge or table edit) names. Otherwise dependent, with the first overlap
 * found named. Both are compared one at a time; the class says what kind of
 * batch a skip or a failure was.
 */
export const classifyBatch = (
  applied: readonly AnyOperation[],
  preRows: readonly Row[],
): BatchClass => {
  if (applied.length < 2) return "disjoint";
  const index = new Map(preRows.map((row, at) => [row.id, at]));
  const targets = applied.map((operation) => {
    const own = blockIdOf(operation);
    const at = index.get(own);
    const named = new Set([own]);
    let merged: string | undefined;
    if (operation.type === "mergeBlockWithNext" && at !== undefined) {
      merged = preRows[at + 1]?.id;
      if (merged !== undefined) named.add(merged);
    }
    const tableIndex =
      at === undefined ? undefined : preRows[at]?.table?.tableIndex;
    const table =
      TABLE_OPERATIONS.has(operation.type) && tableIndex !== undefined
        ? tableIndex
        : undefined;
    if (table !== undefined) {
      for (const row of preRows)
        if (row.table?.tableIndex === table) named.add(row.id);
    }
    const reach = new Set(named);
    if (STRUCTURAL_OPERATIONS.has(operation.type)) {
      const positions = [...named].flatMap((id) => {
        const position = index.get(id);
        return position === undefined ? [] : [position];
      });
      for (const position of positions) {
        for (const near of [position - 1, position + 1]) {
          const id = preRows[near]?.id;
          if (id !== undefined) reach.add(id);
        }
      }
    }
    return { named, reach, merged, table };
  });
  const meets = (a: ReadonlySet<string>, b: ReadonlySet<string>) =>
    [...a].some((id) => b.has(id));
  let found: BatchClass = "disjoint";
  const rank: Record<BatchClass, number> = {
    disjoint: 0,
    "dependent (a structural operation borders another operation's block)": 1,
    "dependent (a merge pulls in another operation's block)": 2,
    "dependent (two operations name one table)": 3,
    "dependent (two operations name one block)": 4,
  };
  const note = (candidate: BatchClass) => {
    if (rank[candidate] > rank[found]) found = candidate;
  };
  for (let i = 0; i < targets.length; i += 1) {
    for (let j = i + 1; j < targets.length; j += 1) {
      const a = targets[i];
      const b = targets[j];
      const first = applied[i];
      const second = applied[j];
      if (!a || !b || !first || !second) continue;
      if (blockIdOf(first) === blockIdOf(second))
        note("dependent (two operations name one block)");
      else if (a.table !== undefined && a.table === b.table)
        note("dependent (two operations name one table)");
      else if (
        (a.merged !== undefined && b.named.has(a.merged)) ||
        (b.merged !== undefined && a.named.has(b.merged))
      )
        note("dependent (a merge pulls in another operation's block)");
      else if (meets(a.named, b.named))
        note("dependent (two operations name one table)");
      else if (meets(a.reach, b.named) || meets(b.reach, a.named))
        note(
          "dependent (a structural operation borders another operation's block)",
        );
    }
  }
  return found;
};

// ---------------------------------------------------------------------------
// Direct ≡ tracked, reject-all ≡ original: replays of a flow's batches
// ---------------------------------------------------------------------------

type TraceEntry = { story: Story; operations: AnyOperation[] };

/**
 * Why two replays stopped being comparable: an engine refusal (one mode
 * refused what the other applied) or an unmet precondition (an operation
 * names a block that reads otherwise in the two). `reason` is the ledger's
 * key, `detail` the batch and operations.
 */
type Parted = { kind: "refused" | "skipped"; reason: string; detail: string };

type Shadows = {
  direct: Reviewer;
  tracked: Reviewer;
  suggested: Reviewer | null;
  /** Where direct first refused what tracked applied; the two part there. */
  parted: Parted | null;
  /** Where the suggested replay first parted from the direct one. */
  suggestedParted: Parted | null;
  /**
   * Comments (by text) one of whose ends a pending deletion still held in the
   * tracked replay when a later batch inserted content. Directly that end had
   * already moved, so what lands between the two places is outside the
   * comment in one replay and inside it in the other; `directTracked` no
   * longer compares them.
   */
  heldComments: Set<string>;
  /** The same for the suggested replay against the direct one (`acceptSuggested`). */
  suggestedHeldComments: Set<string>;
  /** Every batch replayed that tracked applied something of, as sent. */
  trace: TraceEntry[];
  /** The same batches, with only what tracked applied. */
  applied: TraceEntry[];
};

const openShadows = async (
  fixture: Uint8Array,
  suggested: boolean,
): Promise<Shadows> => ({
  direct: await openReviewer(fixture),
  tracked: await openReviewer(fixture),
  suggested: suggested ? await openReviewer(fixture) : null,
  parted: null,
  suggestedParted: null,
  heldComments: new Set(),
  suggestedHeldComments: new Set(),
  trace: [],
  applied: [],
});

const contractBatch = (
  mode: Mode,
  operations: readonly AnyOperation[],
): Batch =>
  ({
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode,
    operations,
  }) as unknown as Batch;

/** The table axis that an operation addresses through a cell's block id. */
const TABLE_OPERATION_AXES: ReadonlyMap<string, "table" | "row" | "column"> =
  new Map([
    ["deleteTable", "table"],
    ["insertTableRow", "row"],
    ["deleteTableRow", "row"],
    ["insertTableColumn", "column"],
    ["deleteTableColumn", "column"],
  ]);

/**
 * The cells of `block`'s table as the reader lists them. Rows and columns
 * pending deletion still count toward the cell layout that insertions and
 * deletions address.
 */
const tableShape = (blocks: readonly Row[], block: Row | undefined): string => {
  const tableIndex = block?.table?.tableIndex;
  if (tableIndex === undefined) return "";
  return blocks
    .flatMap(({ table }) =>
      table?.tableIndex === tableIndex
        ? [`${table.rowIndex}:${table.cellIndex}`]
        : [],
    )
    .join(",");
};

/**
 * The text and address an operation names in the live blocks. A generated
 * paragraph id can identify a different paragraph of equal text in a cell,
 * another cell, or another table when a replay allocated ids differently.
 */
export const replayTarget = (
  blocks: readonly Row[],
  operation: AnyOperation,
): string => {
  const index = blocks.findIndex((block) => block.id === blockIdOf(operation));
  const block = blocks[index];
  if (block === undefined) return "(absent)";
  const next =
    operation.type === "mergeBlockWithNext"
      ? `\u0000${blocks[index + 1]?.text}`
      : "";
  const text = `${block.text}${next}`;
  const table = block.table;
  if (table === undefined) return text;
  const { tableIndex, rowIndex, gridColumnIndex, columnSpan } = table;
  const axis = TABLE_OPERATION_AXES.get(operation.type);
  if (axis !== undefined) {
    const address = {
      table: "",
      row: rowIndex,
      column: `${gridColumnIndex}:${columnSpan}`,
    }[axis];
    return `${text}\u0000${tableIndex}:${address}\u0000${tableShape(blocks, block)}`;
  }
  let paragraphIndex = 0;
  for (let before = 0; before < index; before += 1) {
    const at = blocks[before]?.table;
    if (
      at?.tableIndex === tableIndex &&
      at.rowIndex === rowIndex &&
      at.gridColumnIndex === gridColumnIndex
    )
      paragraphIndex += 1;
  }
  return `${text}\u0000${tableIndex}:${rowIndex}:${gridColumnIndex}:${paragraphIndex}`;
};

type ReplayTargetsOptions = {
  reviewer: Reviewer;
  story: Story;
  operations: readonly AnyOperation[];
};

/** What each operation names, read in `reviewer`. */
const replayTargets = ({
  reviewer,
  story,
  operations,
}: ReplayTargetsOptions) => {
  const rows = rowsOf(reviewer, story);
  return operations.map((operation) => replayTarget(rows, operation));
};

const blockInsertionAnchor = (
  operation: AnyOperation,
): { blockId: string; side: "before" | "after" } | undefined => {
  const blockId = operation["blockId"];
  if (typeof blockId !== "string") return undefined;
  if (operation.type === "insertBeforeBlock")
    return { blockId, side: "before" };
  if (operation.type === "insertAfterBlock") return { blockId, side: "after" };
  if (
    operation.type === "insertTable" ||
    operation.type === "insertSignatureTable"
  )
    return {
      blockId,
      side: operation["position"] === "before" ? "before" : "after",
    };
  return undefined;
};

type GapBlock = {
  readonly type: string;
  readonly paraId?: string;
  readonly content?: readonly unknown[];
  readonly pPrMark?: { readonly kind?: string; readonly deletion?: unknown };
};

/**
 * Whether applied `operations` (in request order) puts a block before `B`
 * ahead of one after `A` where `A` and `B` are adjacent in `directBlocks` but
 * separated by a non-empty pending-deleted paragraph in `otherBlocks`. Per
 * `insertionGap`, a pending-deleted paragraph still holding content parts the
 * two sides so rejecting leaves each block where it was put, whereas an empty
 * pending-deleted paragraph shares one gap with direct mode.
 */
export const pendingDeletedParagraphPartsGap = (
  directBlocks: readonly GapBlock[],
  otherBlocks: readonly GapBlock[],
  story: Story,
  operations: readonly AnyOperation[],
  applied?: ReadonlySet<string>,
): boolean => {
  if (story.type !== "main") return false;
  const active =
    applied === undefined
      ? operations
      : operations.filter((op) => applied.has(op.id));
  const anchors = active.flatMap((op, index) => {
    const anchor = blockInsertionAnchor(op);
    return anchor === undefined ? [] : [{ ...anchor, index }];
  });
  if (anchors.length < 2) return false;
  const indexOf = (blocks: readonly GapBlock[], blockId: string): number =>
    blocks.findIndex(
      (block) => block.type === "paragraph" && block.paraId === blockId,
    );
  for (const first of anchors) {
    if (first.side !== "before") continue;
    for (const second of anchors) {
      if (second.side !== "after" || second.index <= first.index) continue;
      const directA = indexOf(directBlocks, second.blockId);
      const directB = indexOf(directBlocks, first.blockId);
      if (directA < 0 || directB !== directA + 1) continue;
      const otherA = indexOf(otherBlocks, second.blockId);
      const otherB = indexOf(otherBlocks, first.blockId);
      if (otherA < 0 || otherB <= otherA + 1) continue;
      const partedByParagraph = otherBlocks
        .slice(otherA + 1, otherB)
        .some((block) => {
          if (block.type !== "paragraph") return false;
          if ((block.content?.length ?? 0) === 0) return false;
          const mark = block.pPrMark;
          return (
            mark?.kind === "del" ||
            mark?.kind === "moveFrom" ||
            mark?.deletion !== undefined
          );
        });
      if (partedByParagraph) return true;
    }
  }
  return false;
};

/** Operations that put new content at a block boundary. */
const BOUNDARY_INSERTIONS: ReadonlySet<string> = new Set([
  "insertAfterBlock",
  "insertBeforeBlock",
  "insertTable",
  "insertSignatureTable",
  "insertTableRow",
  "insertTableColumn",
]);

/**
 * Comments whose tracked anchor strictly extends the direct one at one end:
 * a pending deletion still holds that end, which directly has moved. (The
 * tracked anchor reads pending deleted text; a deletion inside the range
 * extends neither end.)
 */
const heldEndComments = (direct: Reviewer, tracked: Reviewer): string[] => {
  const settled = new Map(
    commentsOf(direct).map(({ text, anchor }) => [text, anchor]),
  );
  return commentsOf(tracked).flatMap(({ text, anchor }) => {
    const directAnchor = settled.get(text);
    if (directAnchor === undefined || directAnchor === anchor) return [];
    return anchor.startsWith(directAnchor) || anchor.endsWith(directAnchor)
      ? [text]
      : [];
  });
};

/** `view` without the comments `held` names, for a comparison that cannot judge them. */
export const withoutHeldComments = <View extends { comments: string[] }>(
  view: View,
  held: ReadonlySet<string>,
): View => ({
  ...view,
  comments: view.comments.filter(
    (entry) => !held.has(entry.slice(0, entry.indexOf(" @ "))),
  ),
});

const applyBatch = ({
  reviewer,
  story,
  mode,
  operations,
}: ReplayTargetsOptions & { mode: Mode }): Result => {
  const batch = contractBatch(mode, operations);
  return story.type === "main"
    ? reviewer.applyDocumentOperations(batch, {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
      })
    : reviewer.applyDocumentOperationsToStory({
        snapshot: reviewer.snapshotStory(story) ?? panic("The story exists."),
        undefinedReferences: "refuse",
        story,
        batch,
      });
};

/** Which side of its anchor an operation puts a new block on, if any. */
const insertionSide = ({
  type,
  position,
}: AnyOperation): "before" | "after" | undefined => {
  if (type === "insertBeforeBlock") return "before";
  if (type === "insertAfterBlock") return "after";
  if (type === "insertTable") return position === "before" ? "before" : "after";
  return undefined;
};

/**
 * `operations` so that applying them one at a time keeps the blocks put after
 * one anchor in the order listed: each lands right after the anchor, before
 * those already there.
 */
const inTurnOrder = (operations: readonly AnyOperation[]): AnyOperation[] => {
  const after = new Map<string, AnyOperation[]>();
  for (const operation of operations) {
    if (insertionSide(operation) !== "after") continue;
    const listed = after.get(blockIdOf(operation)) ?? [];
    listed.push(operation);
    after.set(blockIdOf(operation), listed);
  }
  return operations.map((operation) =>
    insertionSide(operation) === "after"
      ? (after.get(blockIdOf(operation))?.pop() ?? operation)
      : operation,
  );
};

/**
 * The direct replay with every operation applied on its own, when a batch of
 * the flow puts blocks on both sides of a place. A direct batch orders the
 * blocks of one gap as it lists them (the family "insertions into one gap
 * from both sides"), while a paragraph pending deletion between the sides
 * keeps them apart: then the tracked batch gives what the operations give
 * directly one at a time. `null` when no batch is like that, or one of its
 * operations does not apply on its own.
 */
const directInTurn = async (
  fixture: Uint8Array,
  applied: readonly TraceEntry[],
): Promise<Reviewer | null> => {
  const bothSides = applied.some(({ operations }) => {
    const sides = new Set(operations.map(insertionSide));
    return sides.has("before") && sides.has("after");
  });
  if (!bothSides) return null;
  const reviewer = await openReviewer(fixture);
  for (const { story, operations } of applied) {
    for (const operation of inTurnOrder(operations)) {
      const result = applyBatch({
        reviewer,
        story,
        mode: "direct",
        operations: [operation],
      });
      if (!appliedIds(result).has(operation.id)) return null;
    }
  }
  return reviewer;
};

/**
 * Replay one batch: tracked (and suggested) as sent, direct with only what
 * tracked applied. Whether tracked applied anything.
 */
const replayInto = (
  shadows: Shadows,
  entry: TraceEntry,
  context: string,
): boolean => {
  const { story, operations } = entry;
  // An operation means the same in both documents only while what it names
  // reads the same in both: tracked, a merged paragraph reads apart from the
  // next one until the join is accepted, directly it has joined already.
  const targetsBefore = (reviewer: Reviewer) =>
    replayTargets({ reviewer, story, operations });
  const directTargets =
    shadows.parted === null ? targetsBefore(shadows.direct) : [];
  const trackedTargets =
    shadows.parted === null ? targetsBefore(shadows.tracked) : [];
  const comparingSuggested =
    shadows.suggested !== null &&
    shadows.parted === null &&
    shadows.suggestedParted === null;
  const suggestedTargets =
    comparingSuggested && shadows.suggested
      ? targetsBefore(shadows.suggested)
      : [];
  const preDirectBlocks =
    shadows.parted === null
      ? shadows.direct.toDocument().package.document.content
      : [];
  const preTrackedBlocks =
    shadows.parted === null
      ? shadows.tracked.toDocument().package.document.content
      : [];
  const preSuggestedBlocks =
    comparingSuggested && shadows.suggested !== null
      ? shadows.suggested.toDocument().package.document.content
      : [];
  if (
    shadows.parted === null &&
    operations.some((operation) => BOUNDARY_INSERTIONS.has(operation.type))
  ) {
    for (const text of heldEndComments(shadows.direct, shadows.tracked))
      shadows.heldComments.add(text);
    if (comparingSuggested && shadows.suggested) {
      for (const text of heldEndComments(shadows.direct, shadows.suggested))
        shadows.suggestedHeldComments.add(text);
    }
  }
  const apply = (
    reviewer: Reviewer,
    mode: Mode,
    selected: readonly AnyOperation[],
  ): Result => applyBatch({ reviewer, story, mode, operations: selected });
  const tracked = apply(shadows.tracked, "tracked-changes", operations);
  const suggested = shadows.suggested
    ? apply(shadows.suggested, "suggested", operations)
    : null;
  const applied = appliedIds(tracked);
  if (comparingSuggested && suggested) {
    // The suggested replay compares with the direct one only while it applies
    // what tracked (and so direct) applied, to blocks that read the same.
    const suggestedApplied = appliedIds(suggested);
    const otherwise = operations.filter(
      ({ id }) => applied.has(id) !== suggestedApplied.has(id),
    );
    const differing = operations.filter(
      (operation, index) =>
        suggestedApplied.has(operation.id) &&
        directTargets[index] !== suggestedTargets[index],
    );
    if (otherwise.length > 0) {
      shadows.suggestedParted = {
        kind: "refused",
        reason:
          "the suggested and tracked replays applied different operations",
        detail: `${context}: ${otherwise.map(({ id }) => `${id} ${applied.has(id) ? "applied tracked only" : "applied suggested only"}`).join(", ")}`,
      };
    } else if (differing.length > 0) {
      shadows.suggestedParted = {
        kind: "skipped",
        reason:
          "an operation names a block that reads otherwise suggested than directly",
        detail: `${context}: ${differing.map(({ id }) => id).join(", ")}`,
      };
    } else if (
      pendingDeletedParagraphPartsGap(
        preDirectBlocks,
        preSuggestedBlocks,
        story,
        operations,
        suggestedApplied,
      )
    ) {
      shadows.suggestedParted = {
        kind: "skipped",
        reason:
          "a pending-deleted paragraph parts an insertion gap whose sides meet directly",
        detail: `${context}: insertions on opposite sides of a pending-deleted paragraph`,
      };
    }
  }
  if (applied.size === 0) return false;
  shadows.trace.push(entry);
  shadows.applied.push({
    story,
    operations: operations.filter(({ id }) => applied.has(id)),
  });
  if (shadows.parted === null) {
    const differing = operations.filter(
      (operation, index) =>
        applied.has(operation.id) &&
        directTargets[index] !== trackedTargets[index],
    );
    if (differing.length > 0) {
      shadows.parted = {
        kind: "skipped",
        reason:
          "an operation names a block that reads otherwise tracked than directly",
        detail: `${context}: ${differing.map(({ id }) => id).join(", ")} name blocks that read otherwise`,
      };
      return true;
    }
    if (
      pendingDeletedParagraphPartsGap(
        preDirectBlocks,
        preTrackedBlocks,
        story,
        operations,
        applied,
      )
    ) {
      shadows.parted = {
        kind: "skipped",
        reason:
          "a pending-deleted paragraph parts an insertion gap whose sides meet directly",
        detail: `${context}: insertions on opposite sides of a pending-deleted paragraph`,
      };
      return true;
    }
    const direct = apply(
      shadows.direct,
      "direct",
      operations.filter((operation) => applied.has(operation.id)),
    );
    const directRefused = direct.skipped.filter(({ id }) => applied.has(id));
    if (directRefused.length > 0) {
      shadows.parted = {
        kind: "refused",
        reason: `direct refused what tracked applied (${[...new Set(directRefused.map(({ reason }) => reason))].sort().join(", ")})`,
        detail: `${context}: ${directRefused.map(({ id, reason }) => `${id} ${reason}`).join(", ")}`,
      };
    }
  }
  return true;
};

type ShadowCheck =
  "directTracked" | "rejectTracked" | "rejectSuggested" | "acceptSuggested";

/** The relation each replay check counts against. */
const RELATION_OF_CHECK = {
  directTracked: "directTracked",
  rejectTracked: "rejectAll",
  rejectSuggested: "rejectAll",
  acceptSuggested: "acceptSuggested",
} as const satisfies Record<ShadowCheck, Relation>;

/**
 * The id of the body's last paragraph when the block before it is a table
 * whose every row is pending deletion and the paragraph's own mark stays.
 *
 * Tracked, deleting that paragraph deletes its words and keeps its mark: the
 * markup cannot fold it into the paragraph before the table, because deleting
 * that paragraph's mark runs it into the table once accepted. So, accepted,
 * the tracked replay holds exactly one empty final paragraph more than the
 * direct one, which folds once the table is gone; `directTracked` allows that
 * difference in this shape alone.
 */
const finalAfterDeletedTable = (
  reviewer: Reviewer,
  story: Story,
): string | undefined => {
  if (story.type !== "main") return undefined;
  const blocks = reviewer.toDocument().package.document.content;
  const last = blocks.at(-1);
  const before = blocks.at(-2);
  if (last?.type !== "paragraph" || before?.type !== "table") return undefined;
  if (
    before.rows.length === 0 ||
    !before.rows.every(
      (row) => row.structuralChange?.type === "tableRowDeletion",
    )
  )
    return undefined;
  const mark = last.pPrMark;
  if (
    mark?.kind === "del" ||
    mark?.kind === "moveFrom" ||
    mark?.deletion !== undefined
  )
    return undefined;
  return last.paraId;
};

/**
 * The one difference `finalAfterDeletedTable` states: the other replay ends
 * with that paragraph, empty, and holds one block more than the direct one.
 * `otherRows` without it when exactly that holds (`allowed`), else as given.
 */
export const withoutStatedFinalParagraph = <
  R extends { id: string; text: string; table?: unknown },
>({
  directRows,
  otherRows,
  finalId,
}: {
  directRows: readonly R[];
  otherRows: readonly R[];
  finalId: string | undefined;
}): { rows: readonly R[]; allowed: boolean } => {
  const extra = otherRows.at(-1);
  const allowed =
    finalId !== undefined &&
    otherRows.length === directRows.length + 1 &&
    extra !== undefined &&
    extra.table === undefined &&
    extra.text === "" &&
    extra.id.toUpperCase() === finalId.toUpperCase();
  return { rows: allowed ? otherRows.slice(0, -1) : otherRows, allowed };
};

/** What a replay check found: where the replays differ and the tolerances a pass needed. */
type ShadowOutcome =
  { parted: Parted } | { problems: string[]; tolerated: string[] };

/**
 * `other` (a replay with its changes accepted) against the direct replay, in
 * `story`: started lists named, `held` comments left out, and the one stated
 * `finalAfterDeletedTable` difference allowed. A pass that needed either
 * allowance is tolerated.
 */
const acceptedAgainstDirect = async ({
  direct: directReviewer,
  other: otherReviewer,
  held,
  story,
}: {
  direct: Reviewer;
  other: Reviewer;
  held: ReadonlySet<string>;
  story: Story;
}): Promise<{ found: string[]; tolerated: string[] }> => {
  // A paragraph pending deletion keeps a list's id taken that a direct
  // deletion frees, and a split half that outlives a join can be another
  // block than directly, so neither side's ids or block ids line up.
  // Which paragraphs share a list, and how it renders, is the outcome.
  const acceptedState = async (reviewer: Reviewer) =>
    resolvedState({
      bytes: await save(reviewer),
      resolution: "accept",
      scope: { type: "document", story },
    });
  const view = (
    state: Awaited<ReturnType<typeof resolvedState>>,
    without: ReadonlySet<string>,
  ) =>
    withoutHeldComments(
      settledView({
        rows: nameStartedLists({
          rows: state.rows,
          preRows: [],
          paragraphIdentities: createParagraphIdentityRemapping(),
        }),
        comments: state.comments,
      }),
      without,
    );
  const finalId = finalAfterDeletedTable(otherReviewer, story);
  const direct = await acceptedState(directReviewer);
  const other = await acceptedState(otherReviewer);
  const { rows, allowed } = withoutStatedFinalParagraph({
    directRows: direct.rows,
    otherRows: other.rows,
    finalId,
  });
  const trimmed = allowed ? { ...other, rows: [...rows] } : other;
  const found = differences(view(direct, held), view(trimmed, held));
  if (found.length > 0) return { found, tolerated: [] };
  const none = new Set<string>();
  const needed = [
    ...(allowed ? ["finalAfterDeletedTable"] : []),
    ...(differences(view(direct, none), view(trimmed, none)).length > 0
      ? ["heldComments"]
      : []),
  ];
  return { found, tolerated: needed };
};

/** Accept every pending suggestion of `reviewer` in place; false when one is refused. */
const acceptEverySuggestion = (reviewer: Reviewer): boolean => {
  const tried = new Set<string>();
  for (;;) {
    const next = reviewer
      .exportPendingSuggestions()
      .find(({ suggestionId }) => !tried.has(suggestionId));
    if (next === undefined) return true;
    tried.add(next.suggestionId);
    if (!reviewer.acceptSuggestion(next.suggestionId)) return false;
  }
};

/**
 * Where the replays break `check`, or why they cannot be compared (direct
 * refused what tracked applied, or an operation names blocks that read
 * otherwise). `rejectSuggested` rejects the suggestions in place;
 * `acceptSuggested` accepts them on a fork.
 */
const shadowProblems = async (
  shadows: Shadows,
  check: ShadowCheck,
  fixture: Uint8Array,
): Promise<ShadowOutcome> => {
  if (check === "directTracked" && shadows.parted !== null)
    return { parted: shadows.parted };
  if (check === "acceptSuggested") {
    if (shadows.parted !== null)
      return {
        parted: {
          ...shadows.parted,
          reason: `the direct replay stopped: ${shadows.parted.reason}`,
        },
      };
    if (shadows.suggestedParted !== null)
      return { parted: shadows.suggestedParted };
  }
  const suggested = shadows.suggested;
  if (
    (check === "rejectSuggested" || check === "acceptSuggested") &&
    suggested === null
  )
    return { problems: [], tolerated: [] };
  let accepted: Reviewer | null = null;
  if (check === "acceptSuggested" && suggested) {
    accepted = suggested.fork();
    if (!acceptEverySuggestion(accepted))
      return {
        parted: {
          kind: "refused",
          reason: "a pending suggestion does not accept",
          detail: "acceptSuggestion returned false",
        },
      };
  }
  if (check === "rejectSuggested") suggested?.rejectAll();
  const stories = new Map(
    shadows.trace.map(({ story }) => [JSON.stringify(story), story]),
  );
  const problems: string[] = [];
  const tolerated = new Set<string>();
  let inTurn: Reviewer | null = null;
  for (const [name, story] of stories) {
    let found: string[];
    switch (check) {
      case "directTracked":
      case "acceptSuggested": {
        const other = check === "directTracked" ? shadows.tracked : accepted;
        if (!other) return { problems: [], tolerated: [] };
        const held =
          check === "directTracked"
            ? shadows.heldComments
            : shadows.suggestedHeldComments;
        const against = (direct: Reviewer) =>
          acceptedAgainstDirect({ direct, other, held, story });
        let outcome = await against(shadows.direct);
        if (outcome.found.length > 0) {
          inTurn ??= await directInTurn(fixture, shadows.applied);
          const alone = inTurn === null ? outcome : await against(inTurn);
          if (alone.found.length === 0)
            outcome = {
              found: [],
              tolerated: [...alone.tolerated, "insertionsFromBothSides"],
            };
        }
        found = outcome.found;
        for (const tolerance of outcome.tolerated) tolerated.add(tolerance);
        break;
      }
      case "rejectTracked": {
        const outcome = tolerantDifferences<BlocksView>(
          { blocks: (await resolvedView(fixture, "reject", story)).blocks },
          {
            blocks: (
              await resolvedView(await save(shadows.tracked), "reject", story)
            ).blocks,
          },
          [],
        );
        found = outcome.found;
        for (const tolerance of outcome.needed) tolerated.add(tolerance);
        break;
      }
      case "rejectSuggested": {
        if (!suggested) return { problems: [], tolerated: [] };
        const outcome = tolerantDifferences<BlocksView>(
          { blocks: (await resolvedView(fixture, "reject", story)).blocks },
          {
            blocks: (await resolvedView(await save(suggested), "accept", story))
              .blocks,
          },
          [],
        );
        found = outcome.found;
        for (const tolerance of outcome.needed) tolerated.add(tolerance);
        break;
      }
    }
    problems.push(...found.map((difference) => `${name}: ${difference}`));
  }
  return { problems, tolerated: [...tolerated].sort() };
};

/** The fewest batches and operations of `trace` that still break `check`. */
const minimizeTrace = async (
  fixture: Uint8Array,
  trace: readonly TraceEntry[],
  check: ShadowCheck,
): Promise<TraceEntry[]> => {
  const fails = async (candidate: readonly TraceEntry[]): Promise<boolean> => {
    const shadows = await openShadows(
      fixture,
      check === "rejectSuggested" || check === "acceptSuggested",
    );
    for (const entry of candidate) replayInto(shadows, entry, "minimizing");
    const outcome = await shadowProblems(shadows, check, fixture);
    return "problems" in outcome && outcome.problems.length > 0;
  };
  let current = [...trace];
  for (let index = current.length - 1; index >= 0; index -= 1) {
    const candidate = current.toSpliced(index, 1);
    if (await fails(candidate)) current = candidate;
  }
  for (let index = current.length - 1; index >= 0; index -= 1) {
    for (
      let operation = (current[index]?.operations.length ?? 0) - 1;
      operation >= 0;
      operation -= 1
    ) {
      const entry = current[index];
      if (!entry || entry.operations.length < 2) break;
      const candidate = current.with(index, {
        ...entry,
        operations: entry.operations.toSpliced(operation, 1),
      });
      if (await fails(candidate)) current = candidate;
    }
  }
  return current;
};

// ---------------------------------------------------------------------------
// One flow
// ---------------------------------------------------------------------------

/**
 * A live pre-batch copy, including pending suggestions that a DOCX save
 * drops: the reviewer's own fork, on either engine. The recorder's method
 * wrappers stay with the recorded reviewer.
 */
const cloneReviewer = (reviewer: Reviewer): Reviewer => reviewer.fork();

type Recorded = { story: Story; batch: Batch; result: Result; pre: Reviewer };

export type FlowRelations = {
  /**
   * After a step and the flow's own save: `saved` is that save and its
   * reopened reviewer. Throws when a relation does not hold.
   */
  afterStep: (
    reviewer: Reviewer,
    saved: { bytes: Uint8Array; reopened: Reviewer },
    context: string,
  ) => Promise<void>;
  /** After the last step. */
  finish: () => Promise<void>;
};

/**
 * Start the relations for one flow over `fixture` (the package the flow's
 * `reviewer` was opened from), in the flow's `mode`. Every batch applied to
 * the flow's reviewer is recorded as it applies (the reviewer's own
 * `applyDocumentOperations`, which `suggest_changes` reaches through the
 * bridge, or `applyDocumentOperationsToStory`) and checked at the step's end.
 */

// The reviewer's apply methods as their implementations take every call. Method
// syntax compares parameters both ways, so each overloaded method binds to it;
// the wrappers below forward each call unchanged after its own call site has
// been checked against the overloads.
type ReviewerApplies = {
  apply(
    batch: FolioDocumentOperationBatchInput,
    options: FolioApplyDocumentOperationsOptions,
  ): FolioDocumentOperationResult;
  applyToStory(
    options: FolioApplyDocumentOperationsToStoryOptions,
  ): FolioDocumentOperationResult;
};

export const startRelations = async ({
  fixture,
  reviewer,
  mode,
  seed,
  enforce,
}: {
  fixture: Uint8Array;
  reviewer: Reviewer;
  mode: Mode;
  seed: number;
  /** Throw every relation's failure (true) or none (false), whatever FOLIO_SCENARIO_RELATIONS_ENFORCE says. */
  enforce?: boolean;
}): Promise<FlowRelations> => {
  const on = (relation: Relation) => ENABLED_RELATIONS.has(relation);
  const enforcedHere = (relation: Relation): boolean =>
    enforce ?? ENFORCED_RELATIONS.has(relation);
  for (const relation of RELATIONS) {
    if (on(relation) && enforcedHere(relation))
      LEDGER.relations[relation].enforced = true;
  }
  // Its own stream: the flow's is never drawn from.
  const random: Random = createRandom(seed ^ 0x5eed_4e1a);
  const recorded: Recorded[] = [];
  const instrumented = new WeakSet<Reviewer>();
  const instrument = (target: Reviewer): void => {
    if (instrumented.has(target) || ENABLED_RELATIONS.size === 0) return;
    instrumented.add(target);
    const apply: ReviewerApplies["apply"] =
      target.applyDocumentOperations.bind(target);
    const recordApply: ReviewerApplies["apply"] = (batch, options) => {
      const pre = cloneReviewer(target);
      const result = apply(batch, options);
      recorded.push({
        story: MAIN,
        batch: structuredClone(batch),
        result,
        pre,
      });
      return result;
    };
    target.applyDocumentOperations = recordApply;
    const applyToStory: ReviewerApplies["applyToStory"] =
      target.applyDocumentOperationsToStory.bind(target);
    const recordApplyToStory: ReviewerApplies["applyToStory"] = (options) => {
      const pre = cloneReviewer(target);
      const result = applyToStory(options);
      recorded.push({
        story: structuredClone(options.story),
        batch: structuredClone(options.batch),
        result,
        pre,
      });
      return result;
    };
    target.applyDocumentOperationsToStory = recordApplyToStory;
  };
  instrument(reviewer);

  /**
   * Run one relation's comparison: a failure is recorded in the ledger, then
   * thrown when the relation is enforced, else printed (report-only).
   */
  const guarded = async (
    relation: Relation,
    what: string,
    run: () => Promise<void> | void,
  ): Promise<void> => {
    try {
      await run();
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      record(relation, "failed", what);
      const where = `flow seed ${String(seed)}, ${mode}`;
      recordExample(LEDGER, relation, `${where}: ${message}`);
      if (enforcedHere(relation)) throw error;
      console.warn(`report-only (${where}): ${message}`);
    }
  };

  // The replays of `directTracked`, `rejectAll` and `acceptSuggested`.
  const shadows =
    on("directTracked") || on("rejectAll") || on("acceptSuggested")
      ? await openShadows(fixture, on("rejectAll") || on("acceptSuggested"))
      : null;
  const check = async (which: ShadowCheck, context: string, what: string) => {
    if (!shadows) return;
    const relation = RELATION_OF_CHECK[which];
    if (shadows.trace.length === 0) {
      skipped(relation, "no batch of the flow applied in the replays");
      return;
    }
    await guarded(relation, which, async () => {
      const outcome = await shadowProblems(shadows, which, fixture);
      if ("parted" in outcome) {
        record(relation, outcome.parted.kind, outcome.parted.reason);
        return;
      }
      if (outcome.problems.length === 0) {
        passed(relation, outcome.tolerated);
        return;
      }
      // Minimising replays the trace many times: only for a failure that stops the flow.
      const minimal = enforcedHere(relation)
        ? await minimizeTrace(fixture, shadows.trace, which)
        : shadows.trace;
      throw new Error(
        `${context}: [${relation}] ${what}:\n    ${outcome.problems.join("\n    ")}\n  ${enforcedHere(relation) ? "minimal replay" : "replay"} on the flow's fixture (one batch per line):\n    ${minimal.map((entry) => JSON.stringify(entry)).join("\n    ")}`,
      );
    });
  };

  const compareShadows = async (context: string): Promise<void> => {
    if (!shadows) return;
    if (on("directTracked")) {
      await check(
        "directTracked",
        context,
        "the flow's batches replayed tracked and accepted read otherwise than replayed direct (direct → tracked)",
      );
    }
    if (on("rejectAll")) {
      await check(
        "rejectTracked",
        context,
        "the flow's batches replayed tracked and rejected do not give the fixture back (fixture → rejected)",
      );
    }
    if (on("acceptSuggested")) {
      await check(
        "acceptSuggested",
        context,
        "the flow's batches replayed as suggestions and accepted read otherwise than replayed direct (direct → suggested)",
      );
    }
  };

  const replay = async (
    { story, batch }: Recorded,
    context: string,
  ): Promise<void> => {
    if (!shadows) return;
    if (
      replayInto(
        shadows,
        { story, operations: operationsOf(batch) },
        context,
      ) &&
      FULL
    )
      await compareShadows(context);
  };

  /** `undo` and `batchSequential` on copies of the document before the batch. */
  const onCopies = async (
    { story, batch, result, pre }: Recorded,
    context: string,
  ) => {
    const sequential =
      on("batchSequential") && (FULL || random.chance(SEQUENTIAL_SHARE));
    if (on("batchSequential") && !sequential)
      skipped("batchSequential", "not sampled at the sampled depth");
    if (!on("undo") && !sequential) return;
    const batchMode = (batch.mode ?? "tracked-changes") as Mode;
    const copy = cloneReviewer(pre);
    const preRows = rowsOf(copy, story);
    const preState = exactState(copy);
    const applyToCopy = (target: Reviewer, operations: Batch): Result =>
      story.type === "main"
        ? target.applyDocumentOperations(operations, {
            snapshot: target.snapshot(),
            undefinedReferences: "refuse",
          })
        : target.applyDocumentOperationsToStory({
            snapshot: target.snapshotStory(story) ?? panic("The story exists."),
            undefinedReferences: "refuse",
            story,
            batch: operations,
          });
    const again = applyToCopy(copy, structuredClone(batch));
    const stillInserted = markInsertedIds(copy, story);
    const batchParagraphIdentities = createParagraphIdentityRemapping();
    batchParagraphIdentities.record({
      applied: again.applied,
      mode: batchMode,
    });
    const applied = operationsOf(batch).filter((operation) =>
      appliedIds(again).has(operation.id),
    );
    assert.deepEqual(
      [...appliedIds(again)].sort(),
      [...appliedIds(result)].sort(),
      `${context}: the live pre-batch copy answered differently than the flow reviewer`,
    );
    const batchOutcome =
      sequential && applied.length >= 2
        ? await outcomeView({
            reviewer: copy,
            mode: batchMode,
            story,
            preRows,
            paragraphIdentities: batchParagraphIdentities,
          })
        : null;

    const batchContents =
      batchOutcome === null ? null : contentsView(batchOutcome, copy);

    if (on("undo")) {
      await guarded("undo", "undo", () => {
        if (again.undoHandle === null) {
          if (applied.length === 0) skipped("undo", "nothing applied");
          else refused("undo", "no undo handle");
          return;
        }
        const undone = copy.undoDocumentOperations(again.undoHandle);
        assert.equal(
          undone.status,
          "undone",
          `${context}: [undo] the batch's own undo handle is refused (${types(applied)})`,
        );
        assertSame(
          JSON.parse(exactState(copy)),
          JSON.parse(preState),
          `${context}: [undo] undoing the batch (${types(applied)}) does not give the document before back (before → undone)`,
        );
        checked("undo");
      });
    }

    if (!sequential) return;
    if (batchOutcome === null) {
      skipped("batchSequential", "fewer than two operations applied");
      return;
    }
    // What the contract promises this batch: one at a time, with pre-batch
    // anchors mapped through earlier operations. A skip names the class and
    // the precondition that did not hold.
    const batchClass = classifyBatch(applied, preRows);
    // Taking back an inserted break can remove its paragraph in listed
    // order even when the batch puts a table there first and keeps it.
    const inserted = markInsertedIds(pre, story);
    const retracted = new Set(
      [...inserted].filter((id) => !stillInserted.has(id)),
    );
    /** The applied operations sent one group at a time, against the batch. */
    const replayed = async (
      groups: readonly AnyOperation[][],
      order: "listed" | "planned",
    ): Promise<
      | { type: "skipped"; reason: string; unmapped: boolean }
      | {
          type: "compared";
          problems: string[];
          refusals: string[];
          contents: string[];
        }
    > => {
      const oneByOne = cloneReviewer(pre);
      const paragraphIdentities = createParagraphIdentityRemapping();
      const listsBefore = definedListIds(pre);
      const problems: string[] = [];
      const refusals: string[] = [];
      for (const group of groups) {
        const snapshot =
          story.type === "main"
            ? oneByOne.snapshot()
            : oneByOne.snapshotStory(story);
        if (!snapshot)
          throw new Error(
            `${context}: the story disappeared before sequential replay`,
          );
        const rows = snapshot.blocks as unknown as Row[];
        const contentHashOf = (blockId: string) =>
          snapshot.anchors[blockId]?.contentHash;
        // In listed order a block id names the block as the operations before
        // left it: one they removed is gone, whichever block took its place.
        // A place in its text still follows that text.
        if (
          order === "listed" &&
          group.some(
            ({ type, blockId }) =>
              type !== "splitBlock" &&
              typeof blockId === "string" &&
              preRows.some(({ id }) => id === blockId) &&
              !rows.some(({ id }) => id === blockId),
          )
        ) {
          for (const { blockId } of group)
            if (
              typeof blockId === "string" &&
              inserted.has(blockId) &&
              !rows.some((row) => row.id === blockId)
            )
              retracted.add(blockId);
          return {
            type: "skipped",
            unmapped: true,
            reason: `${batchClass}: an operation names a block an earlier one removed`,
          };
        }
        const restated = group.map((operation) =>
          restate({
            operation,
            preRows,
            rows,
            contentHashOf,
            paragraphIdentities,
          }),
        );
        if (restated.some((operation) => operation === null)) {
          const ids = new Set(rows.map(({ id }) => id));
          return {
            type: "skipped",
            unmapped: group.some((operation) => {
              const id = blockIdOf(operation);
              return !ids.has(paragraphIdentities.resolve(id, ids));
            }),
            reason: `${batchClass}: an operation does not re-resolve one at a time`,
          };
        }
        // A list only paragraphs define goes with its last paragraph. The batch
        // still names it after an earlier operation removed that paragraph (it
        // resolves against the document as read), but no single operation can:
        // the instance is gone by the time it is sent.
        const listsNow = definedListIds(oneByOne);
        if (
          group.some((operation) =>
            statedListIds(operation).some(
              (numId) => listsBefore.has(numId) && !listsNow.has(numId),
            ),
          )
        ) {
          return {
            type: "skipped",
            unmapped: false,
            reason: `${batchClass}: an operation names a list an earlier operation left without paragraphs`,
          };
        }
        const alone = applyToCopy(
          oneByOne,
          batchOf(batch, batchMode, restated as AnyOperation[]),
        );
        paragraphIdentities.record({ applied: alone.applied, mode: batchMode });
        for (const { id, reason } of alone.skipped) {
          if (reason === "noopOperation") continue;
          refusals.push(id);
          problems.push(`${id} refused one at a time: ${reason}`);
        }
      }
      const sequentialOutcome = await outcomeView({
        reviewer: oneByOne,
        mode: batchMode,
        story,
        preRows,
        paragraphIdentities,
      });
      if (refusals.length === 0) {
        problems.push(
          ...differences(batchOutcome, sequentialOutcome).map(
            (d) => `batch → one at a time ${d}`,
          ),
        );
      }
      return {
        type: "compared",
        problems,
        refusals,
        contents: contentsView(sequentialOutcome, oneByOne),
      };
    };
    await guarded("batchSequential", "batchSequential", async () => {
      const differing = (order: string, problems: readonly string[]) =>
        new Error(
          `${context}: [batchSequential] the batch (${batchMode}: ${types(applied)}) leaves otherwise than its operations ${order}:\n  ${problems.join("\n  ")}`,
        );
      const joinSources = markDeletedIds(pre);
      const joinsInto = pendingJoinTargets({
        rows: preRows,
        markDeleted: joinSources,
        wordsDeleted: wordsDeletedIds(pre),
      });
      // An empty join source and the receiver of its words can name one
      // insertion gap. Repeated insertions there keep their listed order.
      const afterAnchor = new Map<string, string>();
      for (const row of preRows) {
        const join = joinsInto.get(row.id);
        if (
          join !== undefined &&
          join.source !== "goesWhole" &&
          (row.text !== "") !== join.keepsWords
        )
          afterAnchor.set(row.id, join.survivor);
      }
      const sent = sentInListedOrder(applied, preRows, afterAnchor);
      const listed =
        sent === null
          ? ({
              type: "skipped",
              unmapped: false,
              reason: "an anchor edited between two insertions after it",
            } as const)
          : await replayed(
              sent.map((operation) => [operation]),
              "listed",
            );
      if (listed.type === "compared" && listed.problems.length === 0) {
        checked("batchSequential", batchClass);
        return;
      }
      // A paragraph whose mark is pending deletion joins the next one once
      // accepted; the batch places a block put after it after that one. A blank
      // one goes whole, and its two sides are one gap.
      const planned = await replayed(
        sequentialGroups({
          applied,
          preRows,
          mode: batchMode,
          inTextBox: liveTextBoxParagraphIds(pre, story),
          joinsInto,
          goWhole: blanksGoingWhole(preRows, joinSources),
          ...(batchMode !== "direct" && {
            markInserted: markInsertedIds(pre, story),
          }),
        }),
        "planned",
      );
      let difference: ListedOrderDifference = "document";
      if (listed.type === "skipped") difference = "keepsUnmapped";
      else if (listed.refusals.length > 0) difference = "applies";
      const preWordsDeleted = wordsDeletedIds(pre);
      const pendingDeleted = new Set(
        [...joinSources].filter((id) => preWordsDeleted.has(id)),
      );
      const batchContext = {
        operations: applied,
        rows: preRows,
        mode: batchMode,
        inBody: story.type === "main",
        retracted,
        markInserted: inserted,
        pendingDeleted,
      };
      const gap = listedOrderGap({ ...batchContext, difference });
      if (planned.type === "compared" && planned.problems.length > 0)
        throw differing("one at a time", planned.problems);
      const known = knownRefusals(batchContext);
      const hasNewRefusal =
        listed.type === "compared" &&
        listed.refusals.some((id) => !known.has(id));
      const isCovered = applied.every(
        (operation) => listedOrderKindOf(operation, preRows) !== null,
      );
      const isKnownPair = gap !== null && !(isCovered && hasNewRefusal);
      const notOrder =
        listed.type === "compared" &&
        listed.refusals.length === 0 &&
        batchContents !== null
          ? contentDifferences(batchContents, listed.contents)
          : null;
      const isBesidePending =
        !isKnownPair &&
        notOrder?.length === 0 &&
        editsBesidePending({
          operations: applied,
          rows: preRows,
          unsettled: new Set([
            ...markDeletedIds(pre),
            ...markInsertedIds(pre, story),
            ...preRows.flatMap(({ id, text }) => (text === "" ? [id] : [])),
          ]),
          struckTables: struckTableIndices(preRows, wordsDeletedIds(pre)),
        });
      if (!isKnownPair && !isBesidePending) {
        if (listed.type === "compared")
          throw differing("in the order listed", [
            ...listed.problems,
            ...(notOrder?.length === 0
              ? ["only the order differs, with nothing pending beside it"]
              : (notOrder ?? [])),
          ]);
        if (listed.unmapped)
          throw differing("in the order listed", [listed.reason]);
      }
      if (planned.type === "skipped") {
        skipped("batchSequential", planned.reason);
        return;
      }
      if (isBesidePending) {
        record("batchSequential", "tolerated", BESIDE_PENDING_FAMILY);
        return;
      }
      if (gap !== null) {
        record("batchSequential", "tolerated", gap);
        return;
      }
      if (listed.type === "compared") return;
      record(
        "batchSequential",
        "tolerated",
        `not restated in the order listed: ${listed.reason}`,
      );
    });
  };

  const readerStability = async (
    live: Reviewer,
    reopened: Reviewer,
    context: string,
  ): Promise<void> => {
    await assertReviewRoundTrip({ live, reopened, context });
    const content = projectContentPair({
      leftRows: live.getContent(),
      rightRows: reopened.getContent(),
    });
    const views = (target: Reviewer, side: "left" | "right") => {
      const aliases = content[side === "left" ? "leftAliases" : "rightAliases"];
      return {
        getContent: content[side],
        snapshot: projectSnapshotIdentities(
          createReviewerBridge(target).snapshot(),
          aliases,
        ),
        toMarkdown: projectMarkdownIdentities(
          comparableMarkdown(toMarkdown(target.toDocument())),
          aliases,
        ) as unknown,
        getComments: projectCommentIdentities(
          target.getComments(),
          aliases,
        ) as unknown,
      };
    };
    const tolerances: Record<
      keyof ReturnType<typeof views>,
      Tolerance<unknown>[]
    > = {
      getContent: [],
      snapshot: [],
      toMarkdown: [],
      getComments: [],
    };
    const a = views(live, "left");
    const b = views(reopened, "right");
    const needed = new Set<string>();
    for (const reader of Object.keys(a) as (keyof typeof a)[]) {
      const { found, needed: tolerated } = tolerantDifferences(
        a[reader],
        b[reader],
        tolerances[reader],
      );
      if (found.length > 0) {
        throw new Error(
          `${context}: [readerStability] ${reader} reads otherwise after the save than before it (before → after):\n    ${found.join("\n    ")}`,
        );
      }
      for (const tolerance of tolerated) needed.add(tolerance);
    }
    passed("readerStability", [...needed].sort());
  };

  return {
    afterStep: async (live, saved, context) => {
      const batches = recorded.splice(0);
      instrument(live);
      const pending = mode === "suggested" && holdsPendingSuggestions(live);
      for (const entry of batches) {
        await replay(entry, context);
        await onCopies(entry, context);
      }
      if (on("saveIdempotent")) {
        await guarded("saveIdempotent", "saveIdempotent", async () => {
          const difference = partDifference(
            saved.bytes,
            await save(saved.reopened),
          );
          assert.equal(
            difference,
            null,
            `${context}: [saveIdempotent] saving the reopened package changes it: ${difference}`,
          );
          checked("saveIdempotent");
        });
      }
      if (on("readerStability")) {
        if (pending)
          skipped(
            "readerStability",
            "pending suggestions stay out of the package",
          );
        else
          await guarded("readerStability", "readerStability", () =>
            readerStability(live, saved.reopened, context),
          );
      }
    },
    finish: async () => {
      if (!shadows) return;
      // Full depth compared after every batch that applied; with none, the
      // flow's end records why the replays had nothing to compare.
      if (!FULL || shadows.trace.length === 0)
        await compareShadows("end of flow");
      if (on("rejectAll") && shadows.suggested) {
        await check(
          "rejectSuggested",
          "end of flow",
          "the flow's batches replayed as suggestions and rejected do not give the fixture back (fixture → rejected)",
        );
      }
    },
  };
};
