/**
 * The laws tracked operations and `resolveRevision` keep, over review-valid
 * synthetic documents (marks of every kind but none on a paragraph that ends
 * its container, deletions nested in insertions). Each tracked operation
 * carries a stamp dated after every change in the document, so it records
 * changes of its own rather than merging into one that was there.
 *
 * Documents are compared under π: equal once the fields a relayout
 * recomputes are dropped, adjacent records alike in everything but their
 * content and ids are merged (a container holding nothing stays: an empty
 * content control is markup of its own), and revision and content-control ids
 * are numbered in document order. π′ also ignores which paragraph's identity (id,
 * attributes, mark run properties) survives a join.
 *
 * - **L1 Accept.** Accepting a tracked operation's revisions gives the direct
 *   operation's result. A tracked insertion that splits another author's
 *   insertion, and a tracked deletion over deleted content, are compared once
 *   those changes are accepted on both sides too.
 * - **L2 Reject.** Rejecting them gives the document back, unless the
 *   operation kept a property change that was there before it. A split whose
 *   new paragraph is the second half gives it back under π′: removing the mark
 *   leaves the paragraph after it, which is the new one.
 * - **L3 Batches.** For a run of tracked operations, rejecting all their
 *   revisions at once equals rejecting each operation's in turn, from the
 *   last or in any other order, and gives the document back. Accepting
 *   every revision in the story (A*) gives the same once the run's have been
 *   accepted operation by operation, in whatever order marks are removed,
 *   and rejecting every one (J*) gives what it gives on the document the run
 *   started from. Orders are compared under π′ with the cut each kept range
 *   marker records, and every result is settled: no kept cut outlives the
 *   pending change it waits on.
 * - **L4 Inverse.** Tracked operations and resolutions are undone exactly by
 *   their inverses, after a JSON round trip too.
 * - **L5 Determinism.** Equal inputs give equal results.
 * - **L6 Locality.** Paragraphs an operation does not touch are the same
 *   objects; it touches only paragraphs it names or resolves.
 * - **L7 Review shape.** No tracked operation leaves a mark on a paragraph
 *   that ends its container, and the seed contract holds.
 * - **Idempotence.** Resolving the same ids again changes nothing; resolved
 *   ids are gone.
 */

import { panic } from "better-result";
import { describe, expect, mock, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { assertExactModel } from "../../../../../test/exactModel";
import { itemAt } from "../../../../../test/itemAt";
import { checkCoverageSample } from "../../../../../test/property-coverage";
import { namedProperty } from "../../../../../test/property-symptoms";
import {
  assertPinnedProperty,
  assertProperty,
  propertyConfig,
  propertyTestTimeout,
  runDetails,
} from "../../../../../test/property-testing";
import { KEPT_CUTS, projectReview } from "../../../../../test/reviewProjection";
import type {
  BookmarkStart,
  Hyperlink,
  InlineSdt,
  InlineWrapper,
  Insertion,
  ParagraphContent,
  Run,
} from "../../model/content";
import type { BlockContent, Document, Paragraph } from "../../model/document";
import {
  type AppliedDocumentOp,
  applyDocumentOp,
  applyDocumentOps,
  stampOf,
} from "../apply";
import { storyParagraphs, withBodyContent } from "../blocks";
import { contractViolation, normalizeForOps } from "../contract";
import { defaultInsertionGap } from "../gaps";
import {
  IDENTITY_SPACES,
  identityKeysIn,
  idKey,
  packageIdentityKeys,
  paragraphIdsIn,
} from "../ids";
import { gapAfterInserted } from "../inline";
import { settledParagraphKeptCuts } from "../keptCut";
import * as keptJoinsModule from "../keptJoins";
import {
  childNodes,
  compareGaps,
  type Gap,
  type InlineNode,
  isCommentAnchor,
  leafSpans,
} from "../leaves";
import { paragraphLength, paragraphLogicalText } from "../offsets";
import { planTrackedDeletion, revisionIdDemand } from "../plan";
import {
  classifyRangeMultiplicity,
  rangeBoundaryDefinitions,
} from "../rangeBoundaries";
import {
  DOCUMENT_OP_REFUSAL_REASONS,
  TRACKED_REFUSAL_REASONS,
} from "../refusal";
import { planRevisionResolution } from "../resolve";
import * as resolvedEdgesModule from "../resolvedEdges";
import {
  isAddedRevision,
  isTrackedWrapper,
  sameParagraphProperties,
  stampedRevisionIds,
} from "../review";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type DocumentOpType,
  OP_STORIES,
  type ResolveRevisionOp,
  REVISION_DECISIONS,
  type RevisionDecision,
  type RevisionStamp,
  SPLIT_HALVES,
} from "../types";
import {
  GENERATED_TRACKED_OP_KINDS,
  independentCopy,
  type OpSeed,
  opSeedArbitrary,
  reviewDocumentArbitrary,
  trackedOpFor,
} from "./documentArbitraries";

setDefaultTimeout(propertyTestTimeout(240_000));

/**
 * Each run applies an operation and checks it several ways, so the base count
 * is kept small: the nightly factor of ten takes it to 10^4, and the five-fold
 * run for changed areas stays within that job's time budget.
 */
const NUM_RUNS = 1000;

type Tally = Map<string, number>;

const count = (tally: Tally, key: string): void => {
  tally.set(key, (tally.get(key) ?? 0) + 1);
};

/**
 * A law that holds because nothing applied proves nothing. Each law also runs
 * on a fixed sample (test/property-coverage.ts) in which every generated kind
 * takes its turn, and that sample's tally must reach every kind: what the
 * property's own seed drew, or how far its run got, decides nothing.
 */
const COVERAGE_RUNS = GENERATED_TRACKED_OP_KINDS.length * 20;
/** Runs of two to six operations: fewer runs reach every kind as often. */
const RUN_COVERAGE_RUNS = GENERATED_TRACKED_OP_KINDS.length * 5;

/** The `index`th seed of a coverage sample, of the kind whose turn it is. */
const inTurn = (seed: OpSeed, index: number): OpSeed => ({
  ...seed,
  kind: index % GENERATED_TRACKED_OP_KINDS.length,
});

/** The seeds of the `index`th run of a coverage sample, each taking its turn. */
const runInTurn = (seeds: readonly OpSeed[], index: number): OpSeed[] =>
  seeds.map((seed, offset) => inTurn(seed, index * 6 + offset));

const expectEveryKindChecked = (tally: Tally): void => {
  for (const kind of GENERATED_TRACKED_OP_KINDS) {
    expect({ kind, checked: (tally.get(kind) ?? 0) > 0 }).toEqual({
      kind,
      checked: true,
    });
  }
};

// ---------------------------------------------------------------------------
// π and π′
// ---------------------------------------------------------------------------

type Projection = "π" | "π′";

const projected = (document: Document, projection: Projection = "π"): unknown =>
  projectReview({ document, projection });

/**
 * π′ with the cut each kept range marker records: every order of resolving
 * the same revisions leaves each marker standing in the same cut.
 */
const projectedWithCuts = (document: Document): unknown =>
  projectReview({ document, projection: "π′", keptCuts: KEPT_CUTS.COMPARED });

const expectEquivalent = (
  actual: Document,
  expected: Document,
  projection: Projection = "π",
): void => {
  expect(projected(actual, projection)).toStrictEqual(
    projected(expected, projection),
  );
};

// ---------------------------------------------------------------------------
// Range boundaries kept by rejection
// ---------------------------------------------------------------------------

type RangeBoundary = { type: keyof typeof BOUNDARY_SIDES; id: number };

const BOUNDARY_SIDES = rangeBoundaryDefinitions();

const isRangeBoundaryType = (type: string): type is RangeBoundary["type"] =>
  Object.hasOwn(BOUNDARY_SIDES, type);

const asRangeBoundary = (value: unknown): RangeBoundary | undefined => {
  if (typeof value !== "object" || value === null) return undefined;
  const type: unknown = Reflect.get(value, "type");
  const id: unknown = Reflect.get(value, "id");
  return typeof type === "string" &&
    isRangeBoundaryType(type) &&
    typeof id === "number"
    ? { type, id }
    : undefined;
};

const boundariesBelow = (
  value: unknown,
  removedAddedAncestors = 0,
): RangeBoundary[] => {
  const boundary = asRangeBoundary(value);
  if (boundary !== undefined) {
    const origins: unknown =
      typeof value === "object" && value !== null
        ? Reflect.get(value, "copyOriginAncestors")
        : undefined;
    // An ordinal names an added source ancestor. Removing its owner removes
    // the copy even when the story has no other boundary of that same side.
    return Array.isArray(origins) &&
      origins.some(
        (ordinal) =>
          typeof ordinal === "number" && ordinal < removedAddedAncestors,
      )
      ? []
      : [boundary];
  }
  if (Array.isArray(value))
    return value.flatMap((child) =>
      boundariesBelow(child, removedAddedAncestors),
    );
  if (typeof value === "object" && value !== null) {
    const type: unknown = Reflect.get(value, "type");
    const depth =
      removedAddedAncestors > 0 && (type === "insertion" || type === "moveTo")
        ? removedAddedAncestors + 1
        : removedAddedAncestors;
    return Object.values(value).flatMap((child) =>
      boundariesBelow(child, depth),
    );
  }
  return [];
};

/**
 * The range boundaries rejecting `ids` keeps from the content it removes: all
 * held in their insertions, but a comment's whole range inside one insertion,
 * which goes with its comment, and a copy of a boundary the document still
 * holds elsewhere (of several copies, the first).
 */
const boundariesKeptByRejecting = (
  document: Document,
  ids: ReadonlySet<number>,
): RangeBoundary[] => {
  const held: RangeBoundary[] = [];
  const outside = new Set<string>();
  const visit = (value: unknown): void => {
    const boundary = asRangeBoundary(value);
    if (boundary !== undefined) {
      outside.add(`${boundary.type}:${boundary.id}`);
      return;
    }
    if (Array.isArray(value)) {
      for (const item of value) visit(item);
      return;
    }
    if (typeof value !== "object" || value === null) return;
    const type: unknown = Reflect.get(value, "type");
    const info: unknown = Reflect.get(value, "info");
    const id =
      typeof info === "object" && info !== null
        ? Reflect.get(info, "id")
        : undefined;
    if (
      (type === "insertion" || type === "moveTo") &&
      typeof id === "number" &&
      ids.has(id)
    ) {
      const inside = boundariesBelow(Reflect.get(value, "content"), 1);
      const whole = new Set(
        inside
          .filter(({ type: kind }) => kind === "commentRangeStart")
          .map(({ id: comment }) => comment)
          .filter((comment) =>
            inside.some(
              ({ type: kind, id: end }) =>
                kind === "commentRangeEnd" && end === comment,
            ),
          ),
      );
      held.push(
        ...inside.filter(
          ({ type: kind, id: range }) =>
            BOUNDARY_SIDES[kind].family !== "comment" || !whole.has(range),
        ),
      );
      return;
    }
    for (const child of Object.values(value)) visit(child);
  };
  visit(document.package.document.content);
  const seen = new Set<string>();
  return held.filter(({ type, id }) => {
    const key = `${type}:${id}`;
    if (outside.has(key) || seen.has(key)) return false;
    seen.add(key);
    return true;
  });
};

/** `document` with the last occurrence of each of `boundaries` taken out; each must be there. */
const withoutBoundaries = (
  document: Document,
  boundaries: readonly RangeBoundary[],
): Document => {
  const copy = structuredClone(document);
  for (const boundary of boundaries) {
    let last: { list: unknown[]; index: number } | undefined;
    const visit = (value: unknown): void => {
      if (Array.isArray(value)) {
        for (const [index, item] of value.entries()) {
          const found = asRangeBoundary(item);
          if (found?.type === boundary.type && found.id === boundary.id)
            last = { list: value, index };
          else visit(item);
        }
        return;
      }
      if (typeof value === "object" && value !== null)
        for (const child of Object.values(value)) visit(child);
    };
    visit(copy.package.document.content);
    expect({ kept: boundary, found: last !== undefined }).toEqual({
      kept: boundary,
      found: true,
    });
    last?.list.splice(last.index, 1);
  }
  return copy;
};

const expectWellFormedRanges = (
  document: Document,
  kept: readonly RangeBoundary[],
): void => {
  const order = boundariesBelow(document.package.document.content);
  const multiplicities = classifyRangeMultiplicity(
    order.map(({ type, id }) => ({
      boundary: `${type}:${id}`,
      range: `${BOUNDARY_SIDES[type].family}:${id}`,
      side: BOUNDARY_SIDES[type].side,
      kept: false,
    })),
  );
  for (const { type, id } of kept) {
    const range = `${BOUNDARY_SIDES[type].family}:${id}`;
    const multiplicity = multiplicities.get(range);
    if (multiplicity?.type !== "pair") continue;
    expect({
      range,
      startsFirst: multiplicity.start < multiplicity.end,
    }).toEqual({
      range,
      startsFirst: true,
    });
  }
};

/**
 * `document` without the paragraphs `holders` names that `expected` no longer
 * has, where their block list keeps another paragraph.
 */
const withoutBoundaryHolders = ({
  document,
  holders,
  expected,
}: {
  document: Document;
  holders: ReadonlySet<string>;
  expected: Document;
}): Document => {
  const standing = new Set(
    storyParagraphs(expected.package.document).map(
      ({ paragraph }) => paragraph.paraId ?? "",
    ),
  );
  const goes = (value: unknown): boolean => {
    if (typeof value !== "object" || value === null) return false;
    const paraId: unknown = Reflect.get(value, "paraId");
    return (
      Reflect.get(value, "type") === "paragraph" &&
      typeof paraId === "string" &&
      holders.has(paraId) &&
      !standing.has(paraId)
    );
  };
  // A container keeps its last paragraph: a holder that is the only one
  // left stands as the paragraph the container ends with.
  const paragraphs = (list: readonly unknown[]): number =>
    list.filter(
      (item) =>
        typeof item === "object" &&
        item !== null &&
        Reflect.get(item, "type") === "paragraph",
    ).length;
  const visit = (value: unknown): void => {
    if (Array.isArray(value)) {
      for (let index = value.length - 1; index >= 0; index -= 1)
        if (paragraphs(value) > 1 && goes(value[index])) value.splice(index, 1);
      for (const item of value) visit(item);
      return;
    }
    if (typeof value === "object" && value !== null)
      for (const child of Object.values(value)) visit(child);
  };
  visit(document.package.document.content);
  return document;
};

/** A run that only records where a layout broke the page, which is no content. */
const recordsLayoutAlone = (item: ParagraphContent): boolean =>
  item.type === "run" &&
  item.content.every(({ type }) => type === "renderedPageBreak");

/** The paragraphs of `document` holding `boundaries` and no content. */
const boundaryHolders = (
  document: Document,
  boundaries: readonly RangeBoundary[],
): Set<string> => {
  const keys = new Set(boundaries.map(({ type, id }) => `${type}:${id}`));
  const isKept = (item: ParagraphContent): boolean => {
    const boundary = asRangeBoundary(item);
    return (
      boundary !== undefined && keys.has(`${boundary.type}:${boundary.id}`)
    );
  };
  return new Set(
    storyParagraphs(document.package.document).flatMap(({ paragraph }) =>
      paragraph.content.some(isKept) &&
      paragraph.content.every(
        (item) => isKept(item) || recordsLayoutAlone(item),
      )
        ? [paragraph.paraId ?? ""]
        : [],
    ),
  );
};

/**
 * Rejecting gives back `expected` but for the range boundaries the removed
 * content held, which stay where it was in well-formed ranges. A paragraph
 * they alone keep, which `expected` no longer has, goes with them: it stands
 * only to hold them where they were, as an empty paragraph after a content
 * control the rejection of its last paragraph's added mark takes in would
 * otherwise go. One that is its container's last paragraph stays: a
 * container always ends with a paragraph.
 */
const expectRejectedTo = ({
  rejected,
  tracked,
  ids,
  expected,
  projection,
}: {
  rejected: Document;
  tracked: Document;
  ids: readonly number[];
  expected: Document;
  projection: Projection;
}): void => {
  const kept = boundariesKeptByRejecting(tracked, new Set(ids));
  expectWellFormedRanges(rejected, kept);
  const stripped = withoutBoundaryHolders({
    document: withoutBoundaries(rejected, kept),
    holders: boundaryHolders(rejected, kept),
    expected,
  });
  assertExactModel(
    projected(stripped, projection),
    projected(expected, projection),
  );
};

// ---------------------------------------------------------------------------
// Operations and their revisions
// ---------------------------------------------------------------------------

const resolveOp = (
  ids: readonly number[],
  decision: RevisionDecision,
): ResolveRevisionOp => ({
  type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
  story: OP_STORIES.MAIN,
  revisionIds: ids,
  decision,
});

/** Resolve ids a law expects to resolve; a refusal is a failure. */
const resolved = (
  document: Document,
  ids: readonly number[],
  decision: RevisionDecision,
): Document => {
  const present = revisionIdsIn(document);
  const wanted = ids.filter((id) => present.has(id));
  if (wanted.length === 0) return document;
  const applied = applyDocumentOp(document, resolveOp(wanted, decision));
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

/** Groups of ids resolved one group after another. */
const resolvedInTurn = (
  document: Document,
  groups: readonly (readonly number[])[],
  decision: RevisionDecision,
): Document => {
  let current = document;
  for (const ids of groups) current = resolved(current, ids, decision);
  return current;
};

/**
 * Every revision in the story resolved one way (A* or J*); `undefined` when
 * resolution refuses a change it does not carry out yet (a join at a section
 * break, a paragraph that would go).
 */
const resolvedAll = (
  document: Document,
  decision: RevisionDecision,
): Document | undefined => {
  const ids = [...storyRevisionIds(document)];
  if (ids.length === 0) return document;
  const applied = applyDocumentOp(document, resolveOp(ids, decision));
  if (applied.isErr()) {
    expect(applied.error.reason).toBe(DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE);
    return undefined;
  }
  return applied.value.document;
};

const revisionIdsIn = (value: unknown): Set<number> => {
  const prefix = `${IDENTITY_SPACES.REVISION}:`;
  return new Set(
    identityKeysIn(value).flatMap((key) =>
      key.startsWith(prefix) ? [Number(key.slice(prefix.length))] : [],
    ),
  );
};

const storyRevisionIds = (document: Document): Set<number> =>
  revisionIdsIn(document.package.document.content);

/** The revision ids of the records in a document's story carrying any of the stamps. */
const stampedIds = (
  document: Document,
  stamps: readonly RevisionStamp[],
): number[] => {
  const paragraphs = storyParagraphs(document.package.document).map(
    ({ paragraph }) => paragraph,
  );
  return stamps.flatMap((stamp) =>
    stampedRevisionIds(paragraphs, stamp, new Set()),
  );
};

/**
 * No deferred seam outlives its blockers: every group a wrapper holds names
 * only revisions still pending in the story. Once every revision in a
 * paragraph is resolved, no group remains in it. No kept cut outlives the
 * pending change it waits on: settling a resolved paragraph changes nothing.
 */
const expectSettled = (document: Document): void => {
  const pending = new Set<number>();
  const groups: { holder: number; blockers: readonly number[] }[] = [];
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (
        node.type === "insertion" ||
        node.type === "deletion" ||
        node.type === "moveFrom" ||
        node.type === "moveTo"
      ) {
        pending.add(node.info.id);
        for (const group of node.resolutionJoins?.deferredRemove ?? [])
          groups.push({ holder: node.info.id, blockers: group.blockers });
      }
      visit(childNodes(node) ?? []);
    }
  };
  for (const { paragraph } of storyParagraphs(document.package.document))
    visit(paragraph.content);
  for (const group of groups)
    expect(group.blockers.filter((id) => !pending.has(id))).toEqual([]);
  expect(settledParagraphKeptCuts(document.package.document)).toEqual([]);
};

/**
 * The operation without its stamp: what it does directly. A tracked join
 * records only a paragraph boundary deletion, so its direct counterpart
 * preserves the authored inline records.
 */
const directOf = (op: DocumentOp): DocumentOp => {
  const direct = { ...op };
  Reflect.deleteProperty(direct, "revision");
  return direct;
};

const paragraphById = (document: Document, id: string): Paragraph | undefined =>
  storyParagraphs(document.package.document).find(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(id),
  )?.paragraph;

const follower = (document: Document, id: string): Paragraph | undefined => {
  const paragraphs = storyParagraphs(document.package.document);
  const at = paragraphs.find(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(id),
  );
  if (at === undefined) return undefined;
  return paragraphs.find(
    (candidate) =>
      candidate.index === at.index + 1 &&
      JSON.stringify(candidate.list) === JSON.stringify(at.list),
  )?.paragraph;
};

/** The leaves of a paragraph between two gaps. */
const leavesBetween = (paragraph: Paragraph, from: Gap, to: Gap) =>
  leafSpans(paragraph.content).filter((span) => {
    const start = compareGaps(span.before, from) >= 0 ? span.before : from;
    const end = compareGaps(span.after, to) <= 0 ? span.after : to;
    return compareGaps(start, end) < 0;
  });

/** The gaps an insertion's content occupies in the direct result. */
const insertedGaps = (
  op: DocumentOp,
  original: Paragraph,
): { from: Gap; to: Gap } | undefined => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_TEXT: {
      return {
        from: {
          offset: op.at.offset,
          zeroWidthBefore: Number.MAX_SAFE_INTEGER,
        },
        to: { offset: op.at.offset + op.text.length, zeroWidthBefore: 0 },
      };
    }
    case DOCUMENT_OP_TYPES.INSERT_CONTENT: {
      const from =
        op.at.zeroWidthBefore === undefined
          ? defaultInsertionGap(original.content, op.at.offset)
          : { offset: op.at.offset, zeroWidthBefore: op.at.zeroWidthBefore };
      return { from, to: gapAfterInserted(from, op.slice.content) };
    }
    default:
      return undefined;
  }
};

/**
 * Changes both sides of L1 accept besides the operation's own: another
 * author's insertions or moves the insertion lands in (and the pieces the
 * tracked one split them into), or deletions and moves away the deletion's
 * range overlaps. `undefined` when the law is not stated for the operation.
 */
const alsoAccepted = (
  document: Document,
  op: DocumentOp,
  direct: Document,
  tracked: AppliedDocumentOp,
): { direct: number[]; tracked: number[] } | undefined => {
  const original = revisionIdsIn(document.package.document.content);
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.INSERT_CONTENT: {
      // Tracked changes the content brings get new ids on each side independently,
      // and their open ends can continue a change around the point.
      if (
        op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
        revisionIdsIn(op.slice.content).size > 0
      ) {
        return undefined;
      }
      const before = paragraphById(document, op.at.blockId);
      const after = paragraphById(direct, op.at.blockId);
      const gaps = before === undefined ? undefined : insertedGaps(op, before);
      if (after === undefined || gaps === undefined)
        return { direct: [], tracked: [] };
      const enclosing = new Set<number>();
      for (const span of leavesBetween(after, gaps.from, gaps.to)) {
        for (const ancestor of span.ancestors) {
          if (
            isTrackedWrapper(ancestor) &&
            (ancestor.type === "insertion" || ancestor.type === "moveTo") &&
            original.has(ancestor.info.id)
          ) {
            enclosing.add(ancestor.info.id);
          }
        }
      }
      if (enclosing.size === 0) return { direct: [], tracked: [] };
      const trackedParagraph = paragraphById(tracked.document, op.at.blockId);
      const pieces = new Set<number>();
      for (const { ancestors } of leafSpans(trackedParagraph?.content ?? [])) {
        for (const ancestor of ancestors) {
          if (
            isTrackedWrapper(ancestor) &&
            (ancestor.type === "insertion" || ancestor.type === "moveTo") &&
            !original.has(ancestor.info.id) &&
            !tracked.revisions.includes(ancestor.info.id)
          ) {
            pieces.add(ancestor.info.id);
          }
        }
      }
      return { direct: [...enclosing], tracked: [...enclosing, ...pieces] };
    }
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS:
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK: {
      // One OOXML property review folds both edits; acceptance resolves the original id too.
      const stamp = stampOf(op);
      const folded = storyParagraphs(tracked.document.package.document).flatMap(
        ({ paragraph }) =>
          (paragraph.propertyChanges ?? []).flatMap(({ info }) =>
            original.has(info.id) &&
            stamp !== undefined &&
            info.author === stamp.author &&
            info.date === stamp.date &&
            info.initials === stamp.initials
              ? [info.id]
              : [],
          ),
      );
      return { direct: folded, tracked: folded };
    }
    case DOCUMENT_OP_TYPES.DELETE_RANGE: {
      const paragraph = paragraphById(document, op.from.blockId);
      if (paragraph === undefined) return { direct: [], tracked: [] };
      const from = {
        offset: op.from.offset,
        zeroWidthBefore:
          op.from.zeroWidthBefore ??
          leafSpans(paragraph.content).filter(
            ({ before, after }) =>
              before.offset === op.from.offset &&
              after.offset === op.from.offset,
          ).length,
      };
      const to = {
        offset: op.to.offset,
        zeroWidthBefore: op.to.zeroWidthBefore ?? 0,
      };
      const removed = new Set<number>();
      for (const span of leavesBetween(paragraph, from, to)) {
        // An empty deletion is a leaf of its own; the others hold the leaf.
        for (const record of [...span.ancestors, span.node]) {
          if (
            isTrackedWrapper(record) &&
            (record.type === "deletion" || record.type === "moveFrom")
          ) {
            removed.add(record.info.id);
          }
        }
      }
      return { direct: [...removed], tracked: [...removed] };
    }
    default:
      return { direct: [], tracked: [] };
  }
};

/**
 * Whether a tracked operation kept a property change its target already
 * carried: rejecting its own revisions then leaves its edit in place.
 */
const keptEarlierChange = (
  document: Document,
  op: DocumentOp,
  known: ReadonlySet<number>,
): boolean => {
  const earlier = (
    changes: readonly { info: { id: number } }[] | undefined,
  ): boolean => (changes ?? []).some((change) => !known.has(change.info.id));
  switch (op.type) {
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS: {
      const paragraph = paragraphById(document, op.from.blockId);
      if (paragraph === undefined) return false;
      const from = { offset: op.from.offset, zeroWidthBefore: 0 };
      const to = { offset: op.to.offset, zeroWidthBefore: 0 };
      return leavesBetween(paragraph, from, to).some(({ ancestors }) =>
        ancestors.some(
          (ancestor) =>
            ancestor.type === "run" && earlier(ancestor.propertyChanges),
        ),
      );
    }
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
      return earlier(paragraphById(document, op.blockId)?.propertyChanges);
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS: {
      const next = paragraphById(document, op.nextBlockId);
      const first = paragraphById(document, op.blockId);
      return (
        first !== undefined &&
        paragraphLength(first) > 0 &&
        !sameParagraphProperties(first.formatting, next?.formatting) &&
        earlier(next?.propertyChanges)
      );
    }
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK: {
      // A new second half takes the pending change, and with it the formatting it started from.
      const paragraph = paragraphById(document, op.at.blockId);
      if (paragraph === undefined || !newSecondHalf(paragraph, op))
        return false;
      const fields = op.newParagraph ?? { formatting: paragraph.formatting };
      return (
        !sameParagraphProperties(fields.formatting, paragraph.formatting) &&
        earlier(paragraph.propertyChanges)
      );
    }
    default:
      return false;
  }
};

/** Whether a split's new paragraph is its second half: then rejecting it leaves the new id. */
const newSecondHalf = (paragraph: Paragraph, op: DocumentOp): boolean =>
  op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK &&
  (op.newHalf ??
    (op.at.offset === paragraphLength(paragraph)
      ? SPLIT_HALVES.SECOND
      : SPLIT_HALVES.FIRST)) === SPLIT_HALVES.SECOND;

/**
 * The projection L2 compares a rejected tracked operation under: π′ for a
 * split whose new paragraph is the second half, since removing its mark
 * leaves that paragraph, under its new id.
 */
const rejectProjection = (document: Document, op: DocumentOp): Projection => {
  if (op.type !== DOCUMENT_OP_TYPES.SPLIT_BLOCK) return "π";
  const paragraph = paragraphById(document, op.at.blockId);
  return paragraph !== undefined && newSecondHalf(paragraph, op) ? "π′" : "π";
};

// ---------------------------------------------------------------------------
// Shape checks
// ---------------------------------------------------------------------------

/** Paragraphs carrying a mark that end their story body or table cell. */
const containerFinalMarks = (document: Document): string[] => {
  const out: string[] = [];
  const visit = (
    list: readonly BlockContent[],
    endsContainer: boolean,
  ): void => {
    for (const [index, block] of list.entries()) {
      const last = index === list.length - 1;
      switch (block.type) {
        case "paragraph":
          if (last && endsContainer && block.pPrMark !== undefined)
            out.push(block.paraId ?? "");
          break;
        case "table":
          for (const row of block.rows)
            for (const cell of row.cells) visit(cell.content, true);
          break;
        case "blockSdt":
        case "blockCustomXml":
          visit(block.content, last && endsContainer);
          break;
        default:
          break;
      }
    }
  };
  visit(document.package.document.content, true);
  return out;
};

const applyAll = (document: Document, ops: readonly DocumentOp[]): Document => {
  const applied = applyDocumentOps(document, ops);
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

/** L4: the inverse restores exactly, after a JSON round trip too, and redoes. */
const expectRestores = (
  applied: AppliedDocumentOp,
  original: Document,
): void => {
  expect(contractViolation(applied.document)).toBeUndefined();
  const restored = applyDocumentOps(applied.document, applied.inverse);
  if (restored.isErr()) throw restored.error;
  expect(restored.value.document).toStrictEqual(original);
  // SAFETY: operations are plain data; this is the journal's round trip.
  const replayed = JSON.parse(JSON.stringify(applied.inverse)) as DocumentOp[];
  expect(applyAll(applied.document, replayed)).toStrictEqual(original);
  expect(
    applyAll(restored.value.document, restored.value.inverse),
  ).toStrictEqual(applied.document);
};

const outcome = (result: ReturnType<typeof applyDocumentOp>) =>
  result.isOk() ? result.value : { refused: result.error.reason };

/** Revision ids to resolve drawn from a document: a random subset of those its story holds. */
const drawIds = (document: Document, picks: readonly boolean[]): number[] =>
  [...storyRevisionIds(document)].filter(
    (_, index) => picks[index % Math.max(1, picks.length)],
  );

const decisionArbitrary = fc.constantFrom(
  REVISION_DECISIONS.ACCEPT,
  REVISION_DECISIONS.REJECT,
);

const kindOf = (op: DocumentOp): DocumentOpType => op.type;

/** Why a tracked operation is refused where the direct one applies. */
const TRACKING_REFUSALS: readonly string[] = [
  ...TRACKED_REFUSAL_REASONS,
  DOCUMENT_OP_REFUSAL_REASONS.INSIDE_TRACKED_DELETION,
  // A tracked change is a record more, whose id a cut may need to name.
  DOCUMENT_OP_REFUSAL_REASONS.NEEDS_NEW_IDS,
  // A tracked deletion keeps a comment anchor only with the range it marks
  // whole; the direct deletion removes a lone anchor with the rest.
  DOCUMENT_OP_REFUSAL_REASONS.DEPENDENT_RECORDS,
];

// ---------------------------------------------------------------------------
// The laws
// ---------------------------------------------------------------------------

/**
 * The pinned counterexample of {@link twoBatchesLaw} where pieces of an
 * inserted link are accepted before the insertion made inside the link.
 */
const JOIN_MEETS_PENDING_INSERTION = {
  seed: 1693779915,
  path: "746:0:0:0:0:0:0:0:0:0:0:0:0:0:0:0:0:0:0:0:0:12:15:1:4:4:4:4:4:4:4:4:4:4:4:4:4:4:4:4:4:4:4:5:6:8:9:10:10:10:10:12:14:17:16:16:20:24:34:36:38:41:41:41:41:41:41:71:71:71:79:7:7:69:61:61:10:51:50:52:53:51:51:51:51:51:51:51:51:51:51:51:51:51:51:51:57:55:50:50:15:14:16:14:14:16:14:14:14:18:16:14:14:14:18:18:18:18:18:18:18:18:20:26:24:25:19:22:22:22:27:27:30:22:24:22:22:24:24:24:24:24:24:24:24:24:24:24:24:24:24:24:24:24:24:26:27:14:14:15:24:24:24:24:24:24:4:4:19:19:19:20:20:17:18:17:22:17:30:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:20:21:20:20:21:8:11:14:14:16:16:16:16:17:16:16",
};

/**
 * The pinned counterexample of {@link atOnceLaw} where a deletion's seam
 * meets a pending insertion of new content with a piece of the record it cut
 * beyond it.
 */
const REMOVAL_SEAM_BESIDE_NEW_CONTENT = {
  seed: 2133206926,
  path: "88:3:6:14:14:15:15:15:15:15:17:18:22:24:29:29:29:29:29:30:30:30:30:30:30:30:30:30:30:30:30:30:30:30:30:30:30:32:33:31:49:39:41:40:8:27:0:1:4:10:23:18:18:18:18:20:18:20:18:18:20:18:29:20:3:18:17:18:17:17:17:18:18:17:17:19:17:17:19:19:19:19:19:19:19:19:19:19:19:19:19:19:19:19:19:19:19:22:37:28:21:21:24:25:33:24:52:42:40:56:17:17:17:55:56:56:58:53:54:58:54:54:54:54:54:54:54:54:54:55:55:55:55:55:55:55:55:55:77:56:61:61:61:62:26:24:24:26:26:29:24:24:24:26:24:24:35:22:21:21:21:21:21:21:21:21:21:31:27:29:27:19:33:24:24:28:28:28:28:28:28:28:28:28:28:28:28:28:28:28:28:28:28:28:30:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29:29",
};

/**
 * Resolving a run's revisions at once leaves the document resolving each
 * operation's in turn does, and rejecting them gives the document back.
 */
const atOnceLaw = (tally: Tally) =>
  fc.property(
    reviewDocumentArbitrary,
    fc.array(opSeedArbitrary, { minLength: 2, maxLength: 6 }),
    (document, seeds: OpSeed[]) => {
      let current = document;
      const stamps: RevisionStamp[] = [];
      const kinds: DocumentOpType[] = [];
      let keptEarlier = false;
      for (const [index, seed] of seeds.entries()) {
        const op = trackedOpFor(current, seed, index);
        const applied = applyDocumentOp(current, op);
        if (applied.isErr()) continue;
        const stamp = stampOf(op);
        if (stamp === undefined) continue;
        keptEarlier ||= keptEarlierChange(
          current,
          op,
          new Set(stampedIds(current, stamps)),
        );
        kinds.push(kindOf(op));
        stamps.push(stamp);
        current = applied.value.document;
      }
      // An operation's revisions: every record carrying its stamp, pieces later
      // operations cut from them included.
      const perOp = stamps.map((stamp) => stampedIds(current, [stamp]));
      const all = perOp.flat();
      if (all.length === 0) return;
      // A kind counts once its revisions reach the checks below.
      for (const [index, ids] of perOp.entries())
        if (ids.length > 0) count(tally, kinds[index] ?? "unknown");
      // The run's own revisions: at once, and one operation's at a time.
      const rejectedAtOnce = resolved(current, all, REVISION_DECISIONS.REJECT);
      const rejectedInTurn = resolvedInTurn(
        current,
        perOp.toReversed(),
        REVISION_DECISIONS.REJECT,
      );
      assertExactModel(
        projectedWithCuts(rejectedAtOnce),
        projectedWithCuts(rejectedInTurn),
      );
      expectSettled(rejectedAtOnce);
      expectSettled(rejectedInTurn);
      // A split at a paragraph's end is given back under the new paragraph's id.
      if (!keptEarlier) {
        expectRejectedTo({
          rejected: rejectedAtOnce,
          tracked: current,
          ids: all,
          expected: document,
          projection: "π′",
        });
      }
      // Every revision (A*, J*): the run's in turn first, or all at once.
      const acceptedInTurn = resolvedInTurn(
        current,
        perOp,
        REVISION_DECISIONS.ACCEPT,
      );
      const allAccepted = resolvedAll(current, REVISION_DECISIONS.ACCEPT);
      const turnAccepted = resolvedAll(
        acceptedInTurn,
        REVISION_DECISIONS.ACCEPT,
      );
      expectSettled(acceptedInTurn);
      if (allAccepted !== undefined && turnAccepted !== undefined) {
        count(tally, "A*");
        expectSettled(allAccepted);
        expectSettled(turnAccepted);
        assertExactModel(
          projectedWithCuts(allAccepted),
          projectedWithCuts(turnAccepted),
        );
      }
      const allRejected = resolvedAll(current, REVISION_DECISIONS.REJECT);
      const originalRejected = resolvedAll(document, REVISION_DECISIONS.REJECT);
      if (allRejected !== undefined && originalRejected !== undefined) {
        count(tally, "J*");
        expectSettled(allRejected);
        expectRejectedTo({
          rejected: allRejected,
          tracked: current,
          ids: all,
          expected: originalRejected,
          projection: "π′",
        });
      }
    },
  );

/**
 * The pinned counterexample of {@link twoBatchesLaw} where a link is
 * rejected while text inserted inside it is pending: the link's kept
 * boundary goes into the piece the accepted text keeps, in any order.
 */
const KEPT_BOUNDARY_INTO_INSERTED_PIECE = {
  seed: 1119828939,
  path: "60:12:10:12:12:12:12:12:12:12:12:12:12:12:12:12:12:12:12:12:12:12:12:22:26:14:22:22:22:31:26:22:22:22:1:31:31:31:31:31:31:31:31:31:31:31:31:31:31:38:37:39:43:44:45:46:46:46:46:46:48:47:47:50:50:26:20:24:37:36:38:44:46:51:52:52:52:52:61:61:62:62:62:62:63:63:3:60:60:60:67:14:39:50:51:18:49:49:16:25:35:23:32:32:32:32:33:32:35:32:33:32:32:32:33:32:33:33:33:33:32:32:34:32:32:33:34:34:34:34:34:34:34:34:34:34:34:34:34:34:34:34:34:34:34:34:34:37:52:38:34:37:37:37:38:37:37:37:43:19:29:32:29:19:15:23:18:22:18:25:27:36:21:26:26:26:26:26:26:26:26:26:26:26:26:26:26:21:26:25:25:25:25:25:26:26:26:26:26:26:26:26:28:26",
};

/** Which orders of a run's operations {@link twoBatchesLaw} resolves one at a time. */
const RESOLUTION_ORDERS = {
  /** The one order the keys draw. */
  DRAWN: "drawn",
  /** Every order, for recorded cases small enough to enumerate. */
  EVERY: "every",
} as const;

type ResolutionOrders =
  (typeof RESOLUTION_ORDERS)[keyof typeof RESOLUTION_ORDERS];

type FoldEveryOrderOptions<Item, State> = {
  items: readonly Item[];
  initial: State;
  step: (state: State, item: Item) => State;
  visit: (state: State) => void;
};

/**
 * `visit` what folding `items` over `initial` gives, for every ordering of
 * them. Orderings that begin alike share the steps they begin with, so `step`
 * must leave the state it is given as it was.
 */
const foldEveryOrder = <Item, State>({
  items,
  initial,
  step,
  visit,
}: FoldEveryOrderOptions<Item, State>): void => {
  if (items.length === 0) {
    visit(initial);
    return;
  }
  for (const [index, item] of items.entries())
    foldEveryOrder({
      items: items.filter((_, other) => other !== index),
      initial: step(initial, item),
      step,
      visit,
    });
};

/** Which decisions on a run's operations {@link twoBatchesLaw} checks. */
const DECISION_SETS = {
  /** The decisions drawn with the run. */
  DRAWN: "drawn",
  /** Every accept or reject decision on each operation, for recorded cases. */
  EVERY: "every",
} as const;

type DecisionSets = (typeof DECISION_SETS)[keyof typeof DECISION_SETS];

/** Every vector of `length` accept or reject decisions. */
const everyDecision = (length: number): RevisionDecision[][] =>
  Array.from({ length: 2 ** length }, (_unused, mask) =>
    Array.from({ length }, (_, index) =>
      Math.floor(mask / 2 ** index) % 2 === 0
        ? REVISION_DECISIONS.ACCEPT
        : REVISION_DECISIONS.REJECT,
    ),
  );

type TwoBatchesLawOptions = {
  orders?: ResolutionOrders;
  decisions?: DecisionSets;
};

/**
 * Resolving a run's accepted and rejected revisions as two batches, in
 * either order, leaves the document resolving each operation's in turn does,
 * in the order the keys draw or in every order, for the decisions drawn or
 * for every decision on each operation. Every order is checked for the drawn
 * decisions; every other decision in the drawn order and as two batches.
 */
const twoBatchesLaw = (
  tally: Tally,
  {
    orders = RESOLUTION_ORDERS.DRAWN,
    decisions: decisionSets = DECISION_SETS.DRAWN,
  }: TwoBatchesLawOptions = {},
) =>
  fc.property(
    reviewDocumentArbitrary,
    fc.array(opSeedArbitrary, { minLength: 2, maxLength: 6 }),
    fc.array(fc.nat(), { minLength: 6, maxLength: 6 }),
    fc.array(decisionArbitrary, { minLength: 6, maxLength: 6 }),
    (document, seeds: OpSeed[], keys: number[], decisions) => {
      let current = document;
      const stamps: RevisionStamp[] = [];
      const kinds: DocumentOpType[] = [];
      for (const [index, seed] of seeds.entries()) {
        const op = trackedOpFor(current, seed, index);
        const applied = applyDocumentOp(current, op);
        if (applied.isErr()) continue;
        const stamp = stampOf(op);
        if (stamp === undefined) continue;
        kinds.push(kindOf(op));
        stamps.push(stamp);
        current = applied.value.document;
      }
      const groups = stamps.map((stamp) => stampedIds(current, [stamp]));
      if (groups.every((ids) => ids.length === 0)) return;
      const drawn = groups.map(
        (_, index) => decisions[index] ?? REVISION_DECISIONS.ACCEPT,
      );
      // A kind counts once its revisions reach the checks below.
      for (const [index, ids] of groups.entries())
        if (ids.length > 0) count(tally, kinds[index] ?? "unknown");
      const decided = new Set(
        groups.flatMap((ids, index) => (ids.length > 0 ? [drawn[index]] : [])),
      );
      if (decided.size > 1) count(tally, "mixed");
      const vectors =
        decisionSets === DECISION_SETS.EVERY
          ? everyDecision(groups.length)
          : [drawn];
      for (const vector of vectors) {
        const perOp = groups.map((ids, index) => ({
          ids,
          decision: vector[index] ?? REVISION_DECISIONS.ACCEPT,
        }));
        const idsDecided = (decision: RevisionDecision): number[] =>
          perOp.flatMap((group) =>
            group.decision === decision ? group.ids : [],
          );
        const accepted = idsDecided(REVISION_DECISIONS.ACCEPT);
        const rejected = idsDecided(REVISION_DECISIONS.REJECT);
        // The operations' revisions in an order the keys draw, earlier
        // operations' before later ones' as often as after.
        const order = perOp
          .map((group, index) => ({
            group,
            key: keys[index] ?? index,
            index,
          }))
          .toSorted(
            (left, right) => left.key - right.key || left.index - right.index,
          )
          .map(({ group }) => group);
        const settledStep = (
          before: Document,
          { ids, decision }: (typeof perOp)[number],
        ): Document => {
          const after = resolved(before, ids, decision);
          expectSettled(after);
          return after;
        };
        let oneByOne = current;
        for (const group of order) oneByOne = settledStep(oneByOne, group);
        const expected = projectedWithCuts(oneByOne);
        if (
          orders === RESOLUTION_ORDERS.EVERY &&
          vector.every((decision, index) => decision === drawn[index])
        )
          foldEveryOrder({
            items: perOp,
            initial: current,
            step: settledStep,
            visit: (folded) =>
              assertExactModel(projectedWithCuts(folded), expected),
          });
        const acceptedFirst = resolved(
          resolved(current, accepted, REVISION_DECISIONS.ACCEPT),
          rejected,
          REVISION_DECISIONS.REJECT,
        );
        expectSettled(acceptedFirst);
        assertExactModel(projectedWithCuts(acceptedFirst), expected);
        const rejectedFirst = resolved(
          resolved(current, rejected, REVISION_DECISIONS.REJECT),
          accepted,
          REVISION_DECISIONS.ACCEPT,
        );
        expectSettled(rejectedFirst);
        assertExactModel(projectedWithCuts(rejectedFirst), expected);
      }
    },
  );

/**
 * The pinned counterexample of {@link rejectedInAnyOrderLaw} where an
 * insertion at a cut control's start is rejected with the insertion beside
 * the control.
 */
const CUT_THROUGH_REMOVED_CHANGE = {
  seed: -127943074,
  path: "1262:8:7:10:13:15:15:15:19:17:1:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:3:19:5:3:3:3:3:3:5:3:3:5:5:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:6:7:8:3:3:3:10:3:14:14:14:15:17:15:14:14:14:14:15:15:15:15:14:14:14:14:14:14:14:14:14:15:15:15:15:15:15:15:15:15:15:15:15:15:15:15:16:16:16:16:16:16:16:16:16:16:16:16:16",
};

/**
 * Rejecting the revisions of a run of operations at once leaves the document
 * rejecting each operation's in an order the keys draw leaves.
 */
const rejectedInAnyOrderLaw = (
  tally: Tally,
  orders: ResolutionOrders = RESOLUTION_ORDERS.DRAWN,
) =>
  fc.property(
    reviewDocumentArbitrary,
    fc.array(opSeedArbitrary, { minLength: 2, maxLength: 6 }),
    fc.array(fc.nat(), { minLength: 6, maxLength: 6 }),
    (document, seeds: OpSeed[], keys: number[]) => {
      let current = document;
      const stamps: RevisionStamp[] = [];
      const kinds: DocumentOpType[] = [];
      for (const [index, seed] of seeds.entries()) {
        const op = trackedOpFor(current, seed, index);
        const applied = applyDocumentOp(current, op);
        if (applied.isErr()) continue;
        const stamp = stampOf(op);
        if (stamp === undefined) continue;
        kinds.push(kindOf(op));
        stamps.push(stamp);
        current = applied.value.document;
      }
      const perOp = stamps.map((stamp) => stampedIds(current, [stamp]));
      const all = perOp.flat();
      if (all.length === 0) return;
      // A kind counts once its revisions reach the check below.
      for (const [index, ids] of perOp.entries())
        if (ids.length > 0) count(tally, kinds[index] ?? "unknown");
      // The operations' revisions in an order the keys draw, earlier
      // operations' before later ones' as often as after.
      const order = perOp
        .map((ids, index) => ({ ids, key: keys[index] ?? index, index }))
        .toSorted(
          (left, right) => left.key - right.key || left.index - right.index,
        )
        .map(({ ids }) => ids);
      const atOnce = resolved(current, all, REVISION_DECISIONS.REJECT);
      const inOrder = resolvedInTurn(current, order, REVISION_DECISIONS.REJECT);
      const expected = projectedWithCuts(inOrder);
      assertExactModel(projectedWithCuts(atOnce), expected);
      if (orders === RESOLUTION_ORDERS.EVERY)
        foldEveryOrder({
          items: perOp,
          initial: current,
          step: (before, ids) =>
            resolved(before, ids, REVISION_DECISIONS.REJECT),
          visit: (folded) =>
            assertExactModel(projectedWithCuts(folded), expected),
        });
      expectSettled(atOnce);
      expectSettled(inOrder);
    },
  );

describe("tracked operations and their resolution", () => {
  test("the rejection oracle follows copied whole-range ownership when only its partner stands outside", () => {
    const standing = {
      type: "moveToRangeStart",
      id: 18,
      name: "move18",
      author: "A",
    } as const;
    const withContent = (content: Paragraph["content"]): Document => ({
      package: {
        document: {
          content: [{ type: "paragraph", paraId: "00000001", content }],
        },
      },
    });
    const original = withContent([standing]);
    // An insertion leaves copies of a standing range out; one written with
    // copies its revision owns still resolves with them.
    const tracked = withContent([
      {
        type: "insertion",
        info: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
        content: [
          { type: "moveToRangeEnd", id: 18, copyOriginAncestors: [0] },
          {
            type: "hyperlink",
            rId: "rId9",
            href: "https://example.org",
            children: [
              {
                type: "inlineWrapper",
                kind: "bidi",
                control: "embedding",
                content: [{ ...standing, copyOriginAncestors: [0] }],
              },
            ],
          },
        ],
        resolutionJoins: { before: 0, after: 0, remove: 0 },
      },
      standing,
    ]);
    const ids = [1];
    expect(boundariesKeptByRejecting(tracked, new Set(ids))).toEqual([]);
    const rejected = applyDocumentOp(
      tracked,
      resolveOp(ids, REVISION_DECISIONS.REJECT),
    );
    if (rejected.isErr()) throw rejected.error;
    expect(rejected.value.document).toStrictEqual(original);
    expectRejectedTo({
      rejected: rejected.value.document,
      tracked,
      ids,
      expected: original,
      projection: "π",
    });
  });

  test("L3: copied bookmark boundaries keep their source position across rejection order", () => {
    const source = normalizeForOps({
      package: {
        document: {
          content: [
            {
              type: "blockSdt",
              properties: { sdtType: "group", id: 1 },
              content: [
                {
                  type: "paragraph",
                  paraId: "00000001",
                  content: [
                    {
                      type: "insertion",
                      info: { id: 1, author: "A" },
                      content: [
                        {
                          type: "deletion",
                          info: {
                            id: 5000,
                            author: "B",
                            date: "2026-01-02T03:04:05Z",
                          },
                          content: [
                            {
                              type: "run",
                              content: [{ type: "text", text: "😀" }],
                            },
                          ],
                        },
                      ],
                    },
                    { type: "run", content: [{ type: "tab" }] },
                    {
                      type: "insertion",
                      info: { id: 2, author: "A" },
                      content: [
                        {
                          type: "mathEquation",
                          display: "inline",
                          ommlXml:
                            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" />',
                        },
                        { type: "bookmarkEnd", id: 3 },
                      ],
                    },
                  ],
                },
                { type: "paragraph", paraId: "00000002", content: [] },
              ],
            },
          ],
        },
      },
    });
    const seeds = [
      {
        kind: 139698728,
        block: 0,
        first: 250843144,
        second: 0,
        third: 0,
        zeroWidth: { first: 0, second: 511108161 },
        depth: 1,
        text: "x",
        formatting: {},
        inherit: true,
        runPatch: {},
        paragraphPatch: {},
        newParagraph: undefined,
        content: [],
        fresh: 268435456,
      } satisfies OpSeed,
      {
        kind: 0,
        block: 0,
        first: 0,
        second: 0,
        third: 0,
        zeroWidth: undefined,
        depth: 1,
        text: "x",
        formatting: {},
        inherit: false,
        runPatch: {},
        paragraphPatch: {},
        newParagraph: undefined,
        content: [],
        fresh: 268435456,
      } satisfies OpSeed,
      {
        kind: 0,
        block: 0,
        first: 0,
        second: 0,
        third: 0,
        zeroWidth: undefined,
        depth: 1,
        text: "x",
        formatting: {},
        inherit: false,
        runPatch: {},
        paragraphPatch: {},
        newParagraph: undefined,
        content: [{ type: "commentRangeEnd", id: 1 }],
        fresh: 268435456,
      } satisfies OpSeed,
    ];
    let current = source;
    const stamps: RevisionStamp[] = [];
    for (const [index, seed] of seeds.entries()) {
      const op = trackedOpFor(current, seed, index);
      const applied = applyDocumentOp(current, op);
      if (applied.isErr()) throw applied.error;
      const stamp = stampOf(op);
      if (stamp === undefined)
        panic("Tracked operation has no revision stamp.");
      stamps.push(stamp);
      current = applied.value.document;
    }

    const perOperationIds = stamps.map((stamp) => stampedIds(current, [stamp]));
    expect(perOperationIds.every((ids) => ids.length > 0)).toBe(true);
    const allIds = perOperationIds.flat();
    const rejectedAtOnce = applyDocumentOp(
      current,
      resolveOp(allIds, REVISION_DECISIONS.REJECT),
    );
    if (rejectedAtOnce.isErr()) throw rejectedAtOnce.error;
    const rejectedInTurn = resolvedInTurn(
      current,
      perOperationIds.toReversed(),
      REVISION_DECISIONS.REJECT,
    );

    assertExactModel(
      projected(rejectedAtOnce.value.document, "π′"),
      projected(rejectedInTurn, "π′"),
    );
    expectRestores(rejectedAtOnce.value, current);

    expectRejectedTo({
      rejected: rejectedAtOnce.value.document,
      tracked: current,
      ids: allIds,
      expected: source,
      projection: "π′",
    });
    const allRejected = resolvedAll(current, REVISION_DECISIONS.REJECT);
    const originalRejected = resolvedAll(source, REVISION_DECISIONS.REJECT);
    if (allRejected === undefined || originalRejected === undefined) {
      panic("The fixture revisions must be resolvable.");
    }
    expectRejectedTo({
      rejected: allRejected,
      tracked: current,
      ids: allIds,
      expected: originalRejected,
      projection: "π′",
    });
  });

  test("L2 rejects an inherited cut containing an inline SDT comment boundary", () => {
    const original: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                {
                  type: "inlineSdt",
                  properties: { sdtType: "richText", id: 1, tag: "clause" },
                  content: [
                    {
                      type: "hyperlink",
                      rId: "rId9",
                      href: "https://example.org",
                      children: [
                        {
                          type: "inlineWrapper",
                          kind: "bidi",
                          control: "embedding",
                          content: [{ type: "commentRangeEnd", id: 1 }],
                        },
                      ],
                    },
                    {
                      type: "hyperlink",
                      rId: "rId9",
                      href: "https://example.org",
                      children: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "aa" }],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
            { type: "paragraph", paraId: "00000002", content: [] },
          ],
        },
      },
    };
    const seed = {
      kind: 8,
      block: 0,
      first: 12_958_492,
      second: 0,
      third: 0,
      zeroWidth: undefined,
      depth: 1,
      text: "x",
      formatting: {},
      inherit: true,
      runPatch: {},
      paragraphPatch: {},
      newParagraph: undefined,
      content: [],
      fresh: 268_435_456,
    } satisfies OpSeed;
    const generated = trackedOpFor(original, seed);
    expect(generated.type).toBe(DOCUMENT_OP_TYPES.INSERT_CONTENT);
    if (generated.type !== DOCUMENT_OP_TYPES.INSERT_CONTENT)
      panic("Expected inherited content insertion.");
    expect(JSON.stringify(generated.slice)).toContain('"commentRangeEnd"');
    // Inside the control, after the comment boundary: an unnamed caret at
    // the control's start stands outside it.
    const op = { ...generated, at: { ...generated.at, zeroWidthBefore: 1 } };

    const tracked = applyDocumentOp(original, op);
    if (tracked.isErr()) throw tracked.error;
    const rejected = applyDocumentOp(
      tracked.value.document,
      resolveOp(tracked.value.revisions, REVISION_DECISIONS.REJECT),
    );
    if (rejected.isErr()) throw rejected.error;
    expectRejectedTo({
      rejected: rejected.value.document,
      tracked: tracked.value.document,
      ids: tracked.value.revisions,
      expected: original,
      projection: "π",
    });

    const rejectionUndone = applyDocumentOps(
      rejected.value.document,
      rejected.value.inverse,
    );
    if (rejectionUndone.isErr()) throw rejectionUndone.error;
    assertExactModel(rejectionUndone.value.document, tracked.value.document);
    const insertionUndone = applyDocumentOps(
      tracked.value.document,
      tracked.value.inverse,
    );
    if (insertionUndone.isErr()) throw insertionUndone.error;
    assertExactModel(insertionUndone.value.document, original);
  });

  test("L3: a split's cut goes on through a paragraph its rejection leaves only kept boundaries", () => {
    // A link split between its tab and its text, then split again at the
    // tab's end, a comment start inserted in the empty paragraph between.
    // Rejecting it all at once rejoins the link around the kept start, as
    // rejecting each change in turn does.
    const link = (content: ParagraphContent[]): Hyperlink => ({
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children: [
        { type: "inlineWrapper", kind: "bidi", control: "embedding", content },
      ],
    });
    const info = (id: number) => ({
      id,
      author: "C",
      date: `2026-03-04T05:00:0${String(id - 1)}Z`,
    });
    const tab: Run = { type: "run", content: [{ type: "tab" }] };
    const text: Run = {
      type: "run",
      content: [{ type: "text", text: "a" }],
    };
    const tracked: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "10000000",
              content: [link([tab])],
              pPrMark: {
                kind: "ins",
                info: info(2),
                resolutionJoin: 0,
                survivor: "first",
                takenOverMark: 1,
              },
            },
            {
              type: "paragraph",
              paraId: "10000001",
              content: [
                {
                  type: "insertion",
                  info: info(3),
                  content: [link([{ type: "commentRangeStart", id: 1 }])],
                  resolutionJoins: { before: 0, after: 0, remove: 0 },
                },
              ],
              pPrMark: { kind: "ins", info: info(1), resolutionJoin: 3 },
            },
            { type: "paragraph", paraId: "00000001", content: [link([text])] },
          ],
        },
      },
    };
    const atOnce = resolved(tracked, [1, 2, 3], REVISION_DECISIONS.REJECT);
    expect(atOnce.package.document.content).toStrictEqual([
      {
        type: "paragraph",
        paraId: "00000001",
        content: [link([tab, { type: "commentRangeStart", id: 1 }, text])],
      },
    ]);
    const oneByOne = resolvedInTurn(
      tracked,
      [[1], [2], [3]],
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(projectedWithCuts(atOnce), projectedWithCuts(oneByOne));
  });

  test("L3: a cut goes on through a control piece its rejection empties", () => {
    // Pieces of a control, the middle one holding only an insertion made at
    // the cut and a link piece cut beside it. Rejecting both at once puts
    // the kept bookmark start into the link the pieces rejoin, as rejecting
    // the inner insertion first does.
    const control = (id: number, content: InlineSdt["content"]): InlineSdt => ({
      type: "inlineSdt",
      properties: { sdtType: "richText", id, tag: "clause" },
      content,
    });
    const link = (children: Hyperlink["children"]): Hyperlink => ({
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children,
    });
    const bidi = (content: ParagraphContent[]): InlineWrapper => ({
      type: "inlineWrapper",
      kind: "bidi",
      control: "embedding",
      content,
    });
    const text = (value: string): Run => ({
      type: "run",
      content: [{ type: "text", text: value }],
    });
    const start = (id: number): BookmarkStart => ({
      type: "bookmarkStart",
      id,
      name: "_Link",
    });
    const tracked: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                control(1, [link([bidi([text("b")])])]),
                {
                  type: "insertion",
                  info: { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
                  content: [link([start(2)])],
                  resolutionJoins: { before: 0, after: 0, remove: 1 },
                },
                control(293649, [
                  {
                    type: "insertion",
                    info: { id: 1, author: "A", date: "2026-03-04T05:00:00Z" },
                    content: [
                      link([{ ...start(1), copyOriginAncestors: [0] }]),
                      link([bidi([text("a")])]),
                    ],
                    resolutionJoins: { before: 1, after: 0, remove: 1 },
                  },
                ]),
                control(293648, [link([start(1)]), link([bidi([text("a")])])]),
              ],
            },
          ],
        },
      },
    };
    const atOnce = resolved(tracked, [1, 2], REVISION_DECISIONS.REJECT);
    expect(atOnce.package.document.content).toStrictEqual([
      {
        type: "paragraph",
        paraId: "00000001",
        content: [
          control(1, [
            link([bidi([text("b")]), start(2), start(1)]),
            link([bidi([text("a")])]),
          ]),
        ],
      },
    ]);
    const oneByOne = resolvedInTurn(
      tracked,
      [[1], [2]],
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(projectedWithCuts(atOnce), projectedWithCuts(oneByOne));
  });

  test("L3: a pending deletion keeps the cut an insertion rejected inside it carried to its edge", () => {
    // A bidi wrapper cut by a link inserted inside a deletion, the piece
    // beyond it opening with an older insertion whose removal joins it back.
    // Rejecting that insertion first, while the deletion still stands, leaves
    // its cut on the deletion, so the pieces rejoin as rejecting it all at
    // once does.
    const bidi = (content: ParagraphContent[]): InlineWrapper => ({
      type: "inlineWrapper",
      kind: "bidi",
      control: "embedding",
      content,
    });
    const text = (value: string): Run => ({
      type: "run",
      content: [{ type: "text", text: value }],
    });
    const deleted = { author: "C", date: "2026-03-04T05:00:01Z" };
    const start: BookmarkStart = {
      type: "bookmarkStart",
      id: 1,
      name: "_Link",
    };
    const tracked: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                bidi([
                  text("a"),
                  {
                    type: "deletion",
                    info: { id: 2, ...deleted },
                    content: [text("a")],
                    resolutionJoins: { before: 2, after: 0, remove: 0 },
                  },
                ]),
                {
                  type: "insertion",
                  info: { id: 4, author: "C", date: "2026-03-04T05:00:03Z" },
                  content: [
                    {
                      type: "hyperlink",
                      rId: "rId9",
                      href: "https://example.org",
                      children: [start],
                    },
                  ],
                  resolutionJoins: { before: 0, after: 0, remove: 0 },
                },
                {
                  type: "deletion",
                  info: { id: 3, ...deleted },
                  content: [
                    bidi([
                      {
                        type: "insertion",
                        info: {
                          id: 1,
                          author: "A",
                          date: "2026-03-04T05:00:00Z",
                        },
                        content: [text("aa")],
                        resolutionJoins: { before: 0, after: 2, remove: 2 },
                      },
                      text("a"),
                    ]),
                  ],
                  resolutionJoins: { before: 0, after: 0, remove: 0 },
                },
              ],
            },
          ],
        },
      },
    };
    const oneByOne = resolvedInTurn(
      tracked,
      [[1], [2, 3], [4]],
      REVISION_DECISIONS.REJECT,
    );
    expect(oneByOne.package.document.content).toStrictEqual([
      {
        type: "paragraph",
        paraId: "00000001",
        content: [bidi([text("aa"), start, text("a")])],
      },
    ]);
    const atOnce = resolved(tracked, [1, 2, 3, 4], REVISION_DECISIONS.REJECT);
    assertExactModel(projectedWithCuts(atOnce), projectedWithCuts(oneByOne));
  });

  test("L3: a paragraph join's deferred seam names the piece a rejoined piece merged into", () => {
    // An insertion split by an inserted paragraph mark. Rejecting the mark
    // first rejoins the insertion's pieces and defers the seam on the piece
    // that stays, so rejecting the insertion then gives what rejecting it
    // all at once does.
    const text = (value: string): Run => ({
      type: "run",
      content: [{ type: "text", text: value }],
    });
    const piece = (id: number, before: number): Insertion => ({
      type: "insertion",
      info: { id, author: "C", date: "2026-03-04T05:00:00Z" },
      content: [text("x")],
      resolutionJoins: { before, after: 2, remove: 2 },
    });
    const tracked: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "10000000",
              content: [text("a"), piece(1, 2)],
              pPrMark: {
                kind: "ins",
                info: { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
                resolutionJoin: 3,
              },
            },
            {
              type: "paragraph",
              paraId: "00000001",
              content: [piece(3, 0), text("a")],
            },
          ],
        },
      },
    };
    const markRejected = resolved(tracked, [2], REVISION_DECISIONS.REJECT);
    expect(markRejected.package.document.content).toStrictEqual([
      {
        type: "paragraph",
        paraId: "00000001",
        content: [
          text("a"),
          {
            ...piece(1, 2),
            content: [text("xx")],
            resolutionJoins: {
              before: 2,
              after: 2,
              remove: 2,
              deferredRemove: [{ depth: 3, blockers: [1] }],
            },
          },
          text("a"),
        ],
      },
    ]);
    const atOnce = resolved(tracked, [1, 2, 3], REVISION_DECISIONS.REJECT);
    expect(atOnce.package.document.content).toStrictEqual([
      { type: "paragraph", paraId: "00000001", content: [text("aa")] },
    ]);
    const oneByOne = resolvedInTurn(
      tracked,
      [[2], [1, 3]],
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(projectedWithCuts(atOnce), projectedWithCuts(oneByOne));
  });

  test("L3: new content between a removed insertion's pending pieces waits on its seam", () => {
    // A link inserted in two pieces (1 and 5) with a move range end inserted
    // between them (2), then a link piece typed at the edge of the second
    // piece (3) and a tab put beside the seam (4). Rejecting 2 while the
    // pieces are pending defers its seam on 3 and 4, as it does once the
    // pieces are accepted: accepting the tab keeps the pieces apart and the
    // range end beside it, whichever batch goes first.
    const text = (value: string): Run => ({
      type: "run",
      content: [{ type: "text", text: value }],
    });
    const link = (content: ParagraphContent[]): Hyperlink => ({
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children: [
        { type: "inlineWrapper", kind: "bidi", control: "embedding", content },
      ],
    });
    const insertion = (
      id: number,
      made: number,
      content: ParagraphContent[],
      joins: NonNullable<Insertion["resolutionJoins"]>,
    ): Insertion => ({
      type: "insertion",
      info: { id, author: "C", date: `2026-03-04T05:00:0${String(made)}Z` },
      content,
      resolutionJoins: joins,
    });
    const none = { before: 0, after: 0, remove: 0 };
    const tracked: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                insertion(1, 0, [link([text("a")])], none),
                insertion(
                  2,
                  1,
                  [
                    { type: "moveToRangeEnd", id: 1 },
                    {
                      type: "hyperlink",
                      rId: "rId9",
                      href: "https://example.org",
                      children: [],
                    },
                  ],
                  { before: 0, after: 0, remove: 4 },
                ),
                insertion(
                  4,
                  3,
                  [{ type: "run", content: [{ type: "tab" }] }],
                  none,
                ),
                insertion(3, 2, [link([text("x")])], {
                  before: 0,
                  after: 5,
                  remove: 0,
                }),
                insertion(5, 0, [link([text("a")])], none),
              ],
            },
          ],
        },
      },
    };
    const accepted = [1, 3, 4, 5];
    const rejectedFirst = resolved(
      resolved(tracked, [2], REVISION_DECISIONS.REJECT),
      accepted,
      REVISION_DECISIONS.ACCEPT,
    );
    expect(rejectedFirst.package.document.content).toStrictEqual([
      {
        type: "paragraph",
        paraId: "00000001",
        content: [
          link([text("a")]),
          { type: "moveToRangeEnd", id: 1 },
          { type: "run", content: [{ type: "tab" }] },
          link([text("xa")]),
        ],
      },
    ]);
    const acceptedFirst = resolved(
      resolved(tracked, accepted, REVISION_DECISIONS.ACCEPT),
      [2],
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(
      projectedWithCuts(rejectedFirst),
      projectedWithCuts(acceptedFirst),
    );
    // New content accepted first stands between the pending pieces too.
    for (const first of [[3], [4], [3, 4]]) {
      const newContentFirst = resolved(
        resolved(
          resolved(tracked, first, REVISION_DECISIONS.ACCEPT),
          [2],
          REVISION_DECISIONS.REJECT,
        ),
        accepted,
        REVISION_DECISIONS.ACCEPT,
      );
      assertExactModel(
        projectedWithCuts(newContentFirst),
        projectedWithCuts(acceptedFirst),
      );
    }
  });

  test("L3: a pending deletion holding a removed insertion's far piece waits on its seam beside a pending piece", () => {
    // A link piece inserted (1), a range start inserted after it (2), a tab
    // put beside that (3) and a pending deletion of a link piece (4) beyond.
    // Rejecting 2 defers its seam on the tab and the deletion holding the
    // far piece, whether 1 is still pending or accepted first: the pending
    // piece presents its link to the deletion's piece as the accepted one
    // does.
    const text = (value: string): Run => ({
      type: "run",
      content: [{ type: "text", text: value }],
    });
    const link = (content: Hyperlink["children"]): Hyperlink => ({
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children: content,
    });
    const info = (id: number, made: number) => ({
      id,
      author: "A",
      date: `2026-03-04T05:00:0${String(made)}Z`,
    });
    const none = { before: 0, after: 0, remove: 0 };
    const tracked: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                {
                  type: "insertion",
                  info: info(1, 1),
                  content: [link([text("a")])],
                  resolutionJoins: none,
                },
                {
                  type: "insertion",
                  info: info(2, 2),
                  content: [{ type: "bookmarkStart", id: 1, name: "_Ref1" }],
                  resolutionJoins: { before: 0, after: 0, remove: 3 },
                },
                {
                  type: "insertion",
                  info: info(3, 3),
                  content: [{ type: "run", content: [{ type: "tab" }] }],
                  resolutionJoins: none,
                },
                {
                  type: "deletion",
                  info: info(4, 1),
                  content: [link([text("b")])],
                  resolutionJoins: { before: 3, after: 0, remove: 3 },
                },
                link([text("c")]),
              ],
            },
          ],
        },
      },
    };
    const deferred = (document: Document) =>
      document.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content.flatMap((node) =>
              (node.type === "insertion" || node.type === "deletion") &&
              node.info.id !== 1
                ? [[node.info.id, node.resolutionJoins?.deferredRemove]]
                : [],
            )
          : [],
      );
    const rejectedFirst = resolved(tracked, [2], REVISION_DECISIONS.REJECT);
    const pieceFirst = resolved(
      resolved(tracked, [1], REVISION_DECISIONS.ACCEPT),
      [2],
      REVISION_DECISIONS.REJECT,
    );
    expect(deferred(rejectedFirst)).toStrictEqual([
      [3, [{ depth: 3, blockers: [3, 4] }]],
      [4, [{ depth: 3, blockers: [3, 4], edge: "start" }]],
    ]);
    expect(deferred(rejectedFirst)).toStrictEqual(deferred(pieceFirst));
  });

  test("L1: accepting a tracked operation's revisions gives the direct operation's result", async () => {
    const law = (tally: Tally) =>
      fc.property(
        reviewDocumentArbitrary,
        opSeedArbitrary,
        (document, seed) => {
          const op = trackedOpFor(document, seed);
          const tracked = applyDocumentOp(document, op);
          const direct = applyDocumentOp(document, directOf(op));
          if (tracked.isErr() && direct.isOk()) {
            // Tracking refuses only what no tracked change can record.
            expect(TRACKING_REFUSALS).toContain(tracked.error.reason);
          }
          if (tracked.isErr() || direct.isErr()) {
            count(tally, "refused");
            return;
          }
          const extra = alsoAccepted(
            document,
            op,
            direct.value.document,
            tracked.value,
          );
          if (extra === undefined) {
            count(tally, "notStated");
            return;
          }
          count(tally, kindOf(op));
          const accepted = resolved(
            tracked.value.document,
            [...tracked.value.revisions, ...extra.tracked],
            REVISION_DECISIONS.ACCEPT,
          );
          const expected = resolved(
            direct.value.document,
            extra.direct,
            REVISION_DECISIONS.ACCEPT,
          );
          expectEquivalent(accepted, expected);
          // Direct and accepted joins share the same conservative seam merge.
          if (op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS) {
            expect(accepted).toStrictEqual(expected);
          }
        },
      );
    await assertProperty(
      namedProperty(
        "review.accept-equals-direct",
        "Accepting a tracked operation's revisions gives the direct result",
        law(new Map()),
      ),
      {
        numRuns: NUM_RUNS,
        id: "L1: accepting a tracked operation's revisions gives the direct operation's result",
      },
    );
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), COVERAGE_RUNS, {
      map: ([document, seed], index) => [document, inTurn(seed, index)],
    });
    expectEveryKindChecked(tally);
  });

  test("L2: rejecting a tracked operation's revisions gives the document back", async () => {
    const law = (tally: Tally) =>
      fc.property(
        reviewDocumentArbitrary,
        opSeedArbitrary,
        (document, seed) => {
          const op = trackedOpFor(document, seed);
          const tracked = applyDocumentOp(document, op);
          if (tracked.isErr()) {
            count(tally, `refused ${op.type} ${tracked.error.reason}`);
            return;
          }
          if (keptEarlierChange(document, op, new Set())) {
            count(tally, "keptEarlierChange");
            return;
          }
          count(tally, kindOf(op));
          const rejected = resolved(
            tracked.value.document,
            tracked.value.revisions,
            REVISION_DECISIONS.REJECT,
          );
          expectRejectedTo({
            rejected,
            tracked: tracked.value.document,
            ids: tracked.value.revisions,
            expected: document,
            projection: rejectProjection(document, op),
          });
        },
      );
    await assertProperty(
      namedProperty(
        "review.reject-restores",
        "Rejecting a tracked operation's revisions gives the document back",
        law(new Map()),
      ),
      {
        numRuns: NUM_RUNS,
        id: "L2: rejecting a tracked operation's revisions gives the document back",
      },
    );
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), COVERAGE_RUNS, {
      map: ([document, seed], index) => [document, inTurn(seed, index)],
    });
    expectEveryKindChecked(tally);
  });

  test("L3: resolving a run's revisions at once equals resolving each operation's in turn", async () => {
    await assertProperty(
      namedProperty(
        "review.at-once-equals-in-turn",
        "Resolving a run's revisions at once equals resolving each operation's in turn",
        atOnceLaw(new Map()),
      ),
      {
        numRuns: NUM_RUNS / 5,
        id: "L3: resolving a run's revisions at once equals resolving each operation's in turn",
      },
    );
    const tally: Tally = new Map();
    await checkCoverageSample(atOnceLaw(tally), RUN_COVERAGE_RUNS, {
      map: ([document, seeds], index) => [document, runInTurn(seeds, index)],
    });
    expectEveryKindChecked(tally);
  });

  test("L3: rejecting a run's revisions at once equals rejecting each operation's in any order", async () => {
    await assertProperty(
      namedProperty(
        "review.reject-any-order",
        "Rejecting a run's revisions at once equals rejecting each operation's in any order",
        rejectedInAnyOrderLaw(new Map()),
      ),
      {
        numRuns: NUM_RUNS / 5,
        id: "L3: rejecting a run's revisions at once equals rejecting each operation's in any order",
      },
    );
    const tally: Tally = new Map();
    await checkCoverageSample(rejectedInAnyOrderLaw(tally), RUN_COVERAGE_RUNS, {
      map: ([document, seeds, keys], index) => [
        document,
        runInTurn(seeds, index),
        keys,
      ],
    });
    expectEveryKindChecked(tally);
  });

  test("L3: every rejection order of a recorded run gives the batch document", async () => {
    await assertPinnedProperty(
      rejectedInAnyOrderLaw(new Map(), RESOLUTION_ORDERS.EVERY),
      {
        id: "L3: every rejection order of a recorded run gives the batch document",
      },
    );
  });

  test("L3: rejecting a split with every other change gives what rejecting them on the unsplit paragraph does", async () => {
    // A paragraph under another reviewer's pending property change and added
    // mark, after a paragraph whose break was added and before an empty one
    // whose break was added, a block it cannot join or a paragraph, split by
    // a tracked edit. Rejecting the split's mark rejoins the paragraph it was
    // cut from before that paragraph's own mark resolves, so its properties
    // stand, also where rejecting the marks after it leaves the paragraphs
    // there standing only for what joins them.
    const leaf = fc.constantFrom<Run>(
      { type: "run", content: [{ type: "text", text: "a" }] },
      { type: "run", content: [{ type: "tab" }] },
      { type: "run", content: [{ type: "renderedPageBreak" }] },
    );
    const law = (tally: Tally) =>
      fc.property(
        fc.record({
          leading: fc.boolean(),
          content: fc.array(leaf, { minLength: 1, maxLength: 3 }),
          centered: fc.boolean(),
          changed: fc.boolean(),
          added: fc.boolean(),
          emptyAfter: fc.boolean(),
          closing: fc.constantFrom("control", "preserved", "paragraph"),
          offset: fc.nat(),
          newHalf: fc.constantFrom(SPLIT_HALVES.FIRST, SPLIT_HALVES.SECOND),
        }),
        ({
          leading,
          content,
          centered,
          changed,
          added,
          emptyAfter,
          closing,
          offset,
          newHalf,
        }) => {
          const first: Paragraph = {
            type: "paragraph",
            paraId: "00000001",
            content: leading
              ? [{ type: "run", content: [{ type: "tab" }] }]
              : [],
          };
          if (leading)
            first.pPrMark = { kind: "ins", info: { id: 4, author: "A" } };
          const paragraph: Paragraph = {
            type: "paragraph",
            paraId: "00000002",
            content,
          };
          if (centered) paragraph.formatting = { alignment: "center" };
          if (changed)
            paragraph.propertyChanges = [
              {
                type: "paragraphPropertyChange",
                info: { id: 1, author: "A" },
                previousFormatting: { alignment: "end" },
              },
            ];
          if (added)
            paragraph.pPrMark = { kind: "ins", info: { id: 2, author: "A" } };
          const after: Paragraph[] = emptyAfter
            ? [
                {
                  type: "paragraph",
                  paraId: "00000004",
                  content: [],
                  formatting: { alignment: "start" },
                  pPrMark: { kind: "ins", info: { id: 5, author: "A" } },
                },
              ]
            : [];
          const last: Paragraph = {
            type: "paragraph",
            paraId: "00000003",
            content: [],
          };
          const endings: Record<typeof closing, BlockContent[]> = {
            control: [
              {
                type: "blockSdt",
                properties: { sdtType: "group", id: 1 },
                content: [last],
              },
            ],
            preserved: [{ type: "preservedBlock", xml: "<w:altChunk/>" }, last],
            paragraph: [last],
          };
          const ending = endings[closing];
          const document = normalizeForOps({
            package: {
              document: { content: [first, paragraph, ...after, ...ending] },
            },
          });
          const stamp: RevisionStamp = {
            id: 3,
            author: "C",
            date: "2026-03-04T05:00:00Z",
          };
          const split = applyDocumentOp(document, {
            type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
            at: {
              story: OP_STORIES.MAIN,
              blockId: "00000002",
              offset: offset % (paragraphLength(paragraph) + 1),
            },
            newBlockId: "10000000",
            newHalf,
            newIds: { revision: [20_000, 20_001], control: [10_000] },
            revision: stamp,
          });
          if (split.isErr()) {
            count(tally, `refused ${split.error.reason}`);
            return;
          }
          const tracked = split.value.document;
          const expected = resolvedAll(document, REVISION_DECISIONS.REJECT);
          const atOnce = resolvedAll(tracked, REVISION_DECISIONS.REJECT);
          const splitFirst = resolvedAll(
            resolved(
              tracked,
              stampedIds(tracked, [stamp]),
              REVISION_DECISIONS.REJECT,
            ),
            REVISION_DECISIONS.REJECT,
          );
          if (
            expected === undefined ||
            atOnce === undefined ||
            splitFirst === undefined
          )
            return;
          count(tally, "checked");
          assertExactModel(projected(atOnce, "π′"), projected(expected, "π′"));
          assertExactModel(
            projected(splitFirst, "π′"),
            projected(expected, "π′"),
          );
        },
      );
    await assertProperty(law(new Map()), {
      numRuns: NUM_RUNS / 5,
      id: "L3: rejecting a split with every other change gives what rejecting them on the unsplit paragraph does",
    });
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), RUN_COVERAGE_RUNS);
    expect(tally.get("checked") ?? 0).toBeGreaterThan(RUN_COVERAGE_RUNS / 2);
  });

  test("L3: rejecting a boundary and the pending deletion it cut gives one document", async () => {
    // A tracked deletion over nested records, then a range boundary inserted
    // inside the deleted range: the insertion cuts the deletion, and the
    // records around it, into two pieces. Rejecting the insertion first
    // leaves its seam waiting on the deletion's pieces; rejecting them then
    // joins only the records the cut went through. Rejecting the deletion
    // first preserves the same seam for the pending boundary.
    const text = (value: string): Run => ({
      type: "run",
      content: [{ type: "text", text: value }],
    });
    const law = (tally: Tally) =>
      fc.property(
        fc.record({
          inControl: fc.boolean(),
          wrapped: fc.boolean(),
          withTail: fc.boolean(),
          pieces: fc.integer({ min: 1, max: 3 }),
          from: fc.nat(),
          to: fc.nat(),
          at: fc.nat(),
        }),
        ({ inControl, wrapped, withTail, pieces, from, to, at }) => {
          const piece = (): Hyperlink["children"][number] =>
            wrapped
              ? {
                  type: "inlineWrapper",
                  kind: "bidi",
                  control: "embedding",
                  content: [text("e")],
                }
              : text("e");
          const nested: ParagraphContent[] = [
            text("cd"),
            {
              type: "hyperlink",
              rId: "rId9",
              href: "https://example.org",
              children: Array.from({ length: pieces }, piece),
            },
          ];
          const control: InlineSdt = {
            type: "inlineSdt",
            properties: { sdtType: "richText", id: 1, tag: "clause" },
            content: nested,
          };
          const paragraph: Paragraph = {
            type: "paragraph",
            paraId: "00000001",
            content: [
              text("ab"),
              ...(inControl ? [control] : nested),
              ...(withTail ? [text("gh")] : []),
            ],
          };
          const document = normalizeForOps({
            package: { document: { content: [paragraph] } },
          });
          const length = paragraphLength(paragraph);
          const start = from % length;
          const end = start + 1 + (to % (length - start));
          const deletion: RevisionStamp = {
            id: 1,
            author: "C",
            date: "2026-03-04T05:00:00Z",
          };
          const insertion: RevisionStamp = {
            id: 2,
            author: "C",
            date: "2026-03-04T05:00:01Z",
          };
          const deleted = applyDocumentOp(document, {
            type: DOCUMENT_OP_TYPES.DELETE_RANGE,
            from: {
              story: OP_STORIES.MAIN,
              blockId: "00000001",
              offset: start,
            },
            to: { story: OP_STORIES.MAIN, blockId: "00000001", offset: end },
            newIds: { revision: [20_000, 20_001], control: [10_000] },
            revision: deletion,
          });
          if (deleted.isErr()) {
            count(tally, `refused ${deleted.error.reason}`);
            return;
          }
          const inserted = applyDocumentOp(deleted.value.document, {
            type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
            at: {
              story: OP_STORIES.MAIN,
              blockId: "00000001",
              offset: start + 1 + (at % (end - start)),
            },
            slice: {
              content: [{ type: "bookmarkEnd", id: 1 }],
              openStart: 0,
              openEnd: 0,
            },
            newIds: { revision: [20_010, 20_011], control: [10_010] },
            revision: insertion,
          });
          if (inserted.isErr()) {
            count(tally, `refused ${inserted.error.reason}`);
            return;
          }
          const tracked = inserted.value.document;
          const perOp = [deletion, insertion].map((stamp) =>
            stampedIds(tracked, [stamp]),
          );
          if (perOp.some((ids) => ids.length === 0)) return;
          // The insertion cut the deletion into pieces.
          if ((perOp[0]?.length ?? 0) > 1) count(tally, "cut");
          const atOnce = resolved(
            tracked,
            perOp.flat(),
            REVISION_DECISIONS.REJECT,
          );
          for (const order of [perOp, perOp.toReversed()]) {
            const oneAtATime = resolvedInTurn(
              tracked,
              order,
              REVISION_DECISIONS.REJECT,
            );
            assertExactModel(
              projectedWithCuts(atOnce),
              projectedWithCuts(oneAtATime),
            );
            expectSettled(oneAtATime);
          }
          expectSettled(atOnce);
        },
      );
    await assertProperty(law(new Map()), {
      numRuns: NUM_RUNS / 5,
      id: "L3: rejecting a boundary and the pending deletion it cut gives one document",
      examples: [
        [
          {
            inControl: true,
            wrapped: false,
            withTail: true,
            pieces: 1,
            from: 2,
            to: 3,
            at: 2,
          },
        ],
        [
          {
            inControl: false,
            wrapped: true,
            withTail: false,
            pieces: 3,
            from: 0,
            to: 6,
            at: 4,
          },
        ],
        [
          {
            inControl: true,
            wrapped: false,
            withTail: true,
            pieces: 2,
            from: 4,
            to: 1,
            at: 0,
          },
        ],
        [
          {
            inControl: false,
            wrapped: true,
            withTail: true,
            pieces: 3,
            from: 5,
            to: 2,
            at: 0,
          },
        ],
        [
          {
            inControl: true,
            wrapped: true,
            withTail: true,
            pieces: 2,
            from: 3,
            to: 2,
            at: 1,
          },
        ],
      ],
    });
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), RUN_COVERAGE_RUNS);
    expect(tally.get("cut") ?? 0).toBeGreaterThan(0);
  });

  test("L3: a cut read through a change the same rejection removes fails the pinned seed", async () => {
    // The test-only break: a cut's edge is read through a tracked change the
    // resolution removes instead of past it, so rejecting an insertion at a
    // control's start together with the insertion beside the control stops
    // the join at the control, while rejecting them in turn goes on into it.
    const original = { ...resolvedEdgesModule };
    mock.module("../resolvedEdges", () => ({
      ...original,
      edgeChainPastRemoved: () => undefined,
    }));
    try {
      const result = await runDetails(
        rejectedInAnyOrderLaw(new Map()),
        // The break is a counterexample on purpose: report nothing.
        propertyConfig({
          ...CUT_THROUGH_REMOVED_CHANGE,
          numRuns: 1,
          endOnFailure: true,
          reporter: () => undefined,
        }),
      );
      expect(result.failed).toBe(true);
    } finally {
      mock.module("../resolvedEdges", () => original);
    }
  });

  test("L3: a run's accepted and rejected revisions resolved as two batches, in either order, equal resolving each operation's in any order", async () => {
    // One decision per operation. resolveRevision takes one decision, so "at
    // once" is two resolutions: every accepted operation's revisions, then
    // every rejected one's, or the other way round. Both give, under π′,
    // what resolving one operation's revisions at a time does, in an order
    // the keys draw, each with its own decision.
    await assertProperty(
      namedProperty(
        "review.two-batches",
        "Accepted and rejected revisions resolved as two batches equal resolving each operation's",
        twoBatchesLaw(new Map()),
      ),
      {
        numRuns: NUM_RUNS / 5,
        id: "L3: a run's accepted and rejected revisions resolved as two batches, in either order, equal resolving each operation's in any order",
      },
    );
    const tally: Tally = new Map();
    await checkCoverageSample(twoBatchesLaw(tally), RUN_COVERAGE_RUNS, {
      // Decisions alternate, so every sampled run of two or more mixes them.
      map: ([document, seeds, keys, decisions], index) => [
        document,
        runInTurn(seeds, index),
        keys,
        decisions.map((_, offset) =>
          (index + offset) % 2 === 0
            ? REVISION_DECISIONS.ACCEPT
            : REVISION_DECISIONS.REJECT,
        ),
      ],
    });
    expectEveryKindChecked(tally);
    expect((tally.get("mixed") ?? 0) > 0).toBe(true);
  });

  test("L3: every order of a recorded run's accepted and rejected revisions, one at a time or as two batches, gives one document", async () => {
    // The recorded cases of the order class, every order checked: a case
    // that still depends on an order the keys did not draw fails here.
    await assertPinnedProperty(
      twoBatchesLaw(new Map(), { orders: RESOLUTION_ORDERS.EVERY }),
      {
        id: "L3: every order of a recorded run's accepted and rejected revisions, one at a time or as two batches, gives one document",
      },
    );
  });

  test("L3: every decision on a recorded run's revisions, one at a time or as two batches, gives one document", async () => {
    // The recorded cases of the decision class: every accept or reject
    // decision on each operation of the run, not only the recorded one,
    // resolved in the drawn order and as two batches either way round, and
    // in every order for the recorded decisions.
    await assertPinnedProperty(
      twoBatchesLaw(new Map(), {
        orders: RESOLUTION_ORDERS.EVERY,
        decisions: DECISION_SETS.EVERY,
      }),
      {
        id: "L3: every decision on a recorded run's revisions, one at a time or as two batches, gives one document",
      },
    );
  });

  const expectEveryDecisionOrder = (
    tracked: Document,
    groups: number[][],
  ): void => {
    expect(groups.every((ids) => ids.length > 0)).toBe(true);
    for (const vector of everyDecision(groups.length)) {
      const decided = groups.map((ids, index) => ({
        ids,
        decision: vector[index] ?? REVISION_DECISIONS.ACCEPT,
      }));
      const idsDecided = (decision: RevisionDecision): number[] =>
        decided.flatMap((group) =>
          group.decision === decision ? group.ids : [],
        );
      const accepted = idsDecided(REVISION_DECISIONS.ACCEPT);
      const rejected = idsDecided(REVISION_DECISIONS.REJECT);
      const acceptedFirst = resolved(
        resolved(tracked, accepted, REVISION_DECISIONS.ACCEPT),
        rejected,
        REVISION_DECISIONS.REJECT,
      );
      expectSettled(acceptedFirst);
      const expected = projectedWithCuts(acceptedFirst);
      const rejectedFirst = resolved(
        resolved(tracked, rejected, REVISION_DECISIONS.REJECT),
        accepted,
        REVISION_DECISIONS.ACCEPT,
      );
      expectSettled(rejectedFirst);
      assertExactModel(projectedWithCuts(rejectedFirst), expected);
      foldEveryOrder({
        items: decided,
        initial: tracked,
        step: (before, { ids, decision }) => resolved(before, ids, decision),
        visit: (oneByOne) => {
          expectSettled(oneByOne);
          assertExactModel(projectedWithCuts(oneByOne), expected);
        },
      });
    }
  };

  test("L3: a bookmark stays on its side of alike links through nested and deferred joins", () => {
    const link = (children: Hyperlink["children"]): Hyperlink => ({
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children,
    });
    const text = (value: string): Run => ({
      type: "run",
      content: [{ type: "text", text: value }],
    });
    const marker: BookmarkStart = {
      type: "bookmarkStart",
      id: 1,
      name: "_Link",
    };
    const insertion = (
      id: number,
      child: Hyperlink,
      after: number,
      before = 0,
    ): Insertion => ({
      type: "insertion",
      info: { id, author: "C", date: `2026-03-04T05:00:0${id}Z` },
      content: [child],
      resolutionJoins: { before, after, remove: before },
    });
    const check = (content: ParagraphContent[]) => {
      const tracked = normalizeForOps({
        package: {
          document: {
            content: [{ type: "paragraph", paraId: "00000001", content }],
          },
        },
      });
      expectEveryDecisionOrder(tracked, [[1], [2], [3]]);
    };
    // Two edits made inside a link. The outer edit still wraps its bookmark
    // when the middle one goes first.
    check([
      insertion(3, link([{ ...text("x"), formatting: { bold: true } }]), 2),
      insertion(2, link([text("x")]), 3),
      insertion(
        1,
        link([{ type: "run", content: [{ type: "tab" }] }, marker]),
        0,
      ),
    ]);
    // An independent bookmark between alike pieces. The last insertion
    // joins away from it, into the right piece.
    check([
      link([text("a")]),
      insertion(2, link([marker]), 0),
      insertion(3, link([text("x")]), 4),
      insertion(1, link([text("x")]), 3, 1),
      link([text("a")]),
    ]);
    // A deletion runs from a link into plain text (or the reverse), and
    // the bookmark cuts either the joined link or an adjacent plain run.
    for (const linkFirst of [true, false]) {
      for (const insideLink of [true, false]) {
        const deletion = (id: number, content: (Run | Hyperlink)[]) =>
          ({
            type: "deletion",
            info: { id, author: "C", date: "2026-03-04T05:00:01Z" },
            content,

            resolutionJoins: {
              before: linkFirst ? 2 : 1,
              after: linkFirst ? 1 : 2,
              remove: 0,
            },
          }) as const;
        const piece = link([text("a")]);
        const retained = link([text("retained")]);
        const cut = insideLink ? piece : text("a");
        const outer = insideLink ? [piece] : [piece, cut];
        const middle: Insertion = {
          ...insertion(3, link([marker]), 0),
          resolutionJoins: { before: 0, after: 0, remove: insideLink ? 4 : 3 },
        };
        const content = [
          linkFirst ? retained : text("plain"),
          deletion(1, linkFirst ? outer : [text("gone"), cut]),
          middle,
          deletion(2, linkFirst ? [cut, text("gone")] : outer.toReversed()),
          linkFirst ? text("plain") : retained,
        ];
        const tracked = normalizeForOps({
          package: {
            document: {
              content: [{ type: "paragraph", paraId: "00000001", content }],
            },
          },
        });
        expectEveryDecisionOrder(tracked, [[1, 2], [3]]);
        const kept = resolved(
          resolved(tracked, [1, 2], REVISION_DECISIONS.ACCEPT),
          [3],
          REVISION_DECISIONS.REJECT,
        );
        const nodes = paragraphById(kept, "00000001")?.content;
        if (!insideLink) {
          expect(nodes?.at(1)).toEqual(marker);
          continue;
        }
        const edge = nodes?.at(linkFirst ? 0 : -1);
        expect(
          edge?.type === "hyperlink" && edge.children.at(linkFirst ? -1 : 0),
        ).toEqual(marker);
      }
    }
  });

  test("L3: rejecting section-opening splits keeps the final paragraph before trailing boundaries", () => {
    const mark = (id: number) =>
      ({
        kind: "ins",
        info: { id, author: "A" },
      }) as const;
    const tracked = normalizeForOps({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              sectionProperties: { pageWidth: 11906 },
              content: [],
            },
            {
              type: "paragraph",
              paraId: "00000002",
              content: [
                { type: "run", content: [{ type: "text", text: "a" }] },
              ],
              pPrMark: { ...mark(2), resolutionJoin: 0 },
            },
            {
              type: "paragraph",
              paraId: "00000003",
              content: [],
              formatting: { alignment: "end" },
              pPrMark: mark(1),
            },
            { type: "bookmarkStart", id: 90, name: "_GoBack" },
          ],
        },
      },
    });
    const rejected = resolved(tracked, [1, 2], REVISION_DECISIONS.REJECT);
    expect(paragraphById(rejected, "00000003")).toMatchObject({
      formatting: { alignment: "end" },
      content: [{ type: "run", content: [{ type: "text", text: "a" }] }],
    });
    expectEquivalent(
      rejected,
      resolvedInTurn(tracked, [[2], [1]], REVISION_DECISIONS.REJECT),
    );
  });

  test("L3: every decision on a link split around a kept bookmark gives one document in every order", () => {
    // Two insertions open a pending link, a bookmark is inserted between
    // their pieces and the link's rest, and a deletion takes both pieces
    // back: every decision on each operation, resolved one at a time in
    // every order or as two batches either way round, gives one document.
    const at = { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 };
    const initial = normalizeForOps({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: at.blockId,
              content: [
                {
                  type: "insertion",
                  info: { id: 1, author: "A" },
                  content: [
                    {
                      type: "hyperlink",
                      rId: "rId9",
                      href: "https://example.org",
                      children: [{ type: "run", content: [{ type: "tab" }] }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    });
    const revisions = [2, 3, 4, 5, 6].map((id, index) => ({
      id,
      author: "C",
      date: `2026-03-04T05:00:0${index}Z`,
    }));
    const ops = [
      { type: DOCUMENT_OP_TYPES.INSERT_TEXT, at, text: "x", runProps: {} },
      { type: DOCUMENT_OP_TYPES.INSERT_TEXT, at, text: "x", runProps: {} },
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: { ...at, offset: 2 },
        slice: {
          content: [{ type: "bookmarkStart", id: 1, name: "_Ref1" }],
          openStart: 0,
          openEnd: 0,
        },
      },
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at,
        to: { ...at, offset: 2 },
      },
      { type: DOCUMENT_OP_TYPES.INSERT_TEXT, at, text: "x", runProps: {} },
    ] as const satisfies readonly DocumentOp[];
    let tracked = initial;
    for (const [index, op] of ops.entries()) {
      const revision = itemAt(revisions, index);
      const result = applyDocumentOp(tracked, {
        ...op,
        revision,
        newIds: { revision: [303648, 303649, 303650, 303651] },
      });
      if (result.isErr()) throw result.error;
      tracked = result.value.document;
    }
    const groups = revisions.map((revision) => stampedIds(tracked, [revision]));
    expectEveryDecisionOrder(tracked, groups);
  });

  test("L3: accepting a deletion through a bookmarked link rejoins the surviving link", () => {
    const at = { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 };
    const initial = normalizeForOps({
      package: {
        document: {
          content: [{ type: "paragraph", paraId: at.blockId, content: [] }],
        },
      },
    });
    const link = {
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children: [
        { type: "bookmarkStart", id: 1, name: "_Link" },
        { type: "run", content: [{ type: "text", text: "a" }] },
      ],
    } satisfies Hyperlink;
    const revisions = [1, 2, 303649].map((id, index) => ({
      id,
      author: "C",
      date: `2026-03-04T05:00:0${index}Z`,
    }));
    const ops = [
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at,
        slice: {
          content: [
            link,
            { type: "preservedInline", xml: "<w:customXml/>", text: "c" },
          ],
          openStart: 0,
          openEnd: 0,
        },
      },
      {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: { ...at, offset: 1 },
        text: "x",
        runProps: {},
      },
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at,
        to: { ...at, offset: 1 },
      },
    ] as const satisfies readonly DocumentOp[];
    let tracked = initial;
    for (const [index, op] of ops.entries()) {
      const revision = itemAt(revisions, index);
      const result = applyDocumentOp(tracked, {
        ...op,
        revision,
        newIds: { revision: [303648, 303649, 303650, 303651] },
      });
      if (result.isErr()) throw result.error;
      tracked = result.value.document;
    }
    const groups = revisions.map((revision) => stampedIds(tracked, [revision]));
    const atOnce = resolved(tracked, groups.flat(), REVISION_DECISIONS.ACCEPT);
    expect(atOnce.package.document.content.at(0)?.type).toBe("paragraph");
    const paragraph = paragraphById(atOnce, at.blockId);
    expect(paragraph?.content.map(({ type }) => type)).toEqual([
      "hyperlink",
      "preservedInline",
    ]);
    foldEveryOrder({
      items: groups,
      initial: tracked,
      step: (before, ids) => resolved(before, ids, REVISION_DECISIONS.ACCEPT),
      visit: (oneAtATime) => {
        expectSettled(oneAtATime);
        assertExactModel(
          projectedWithCuts(atOnce),
          projectedWithCuts(oneAtATime),
        );
      },
    });
  });

  test("L3: a kept piece's join left on the piece fails the pinned two-batch seed", async () => {
    // The test-only break: a kept piece's join that meets a pending
    // insertion made inside its record stays on the piece, so accepting the
    // insertion afterwards leaves three links where accepting everything at
    // once leaves one.
    const original = { ...keptJoinsModule };
    mock.module("../keptJoins", () => ({
      ...original,
      handJoin: ({ node }: Parameters<typeof original.handJoin>[0]) => ({
        node,
        takesKept: false,
      }),
    }));
    try {
      const result = await runDetails(
        twoBatchesLaw(new Map()),
        // The break is a counterexample on purpose: report nothing.
        propertyConfig({
          ...JOIN_MEETS_PENDING_INSERTION,
          numRuns: 1,
          endOnFailure: true,
          reporter: () => undefined,
        }),
      );
      expect(result.failed).toBe(true);
    } finally {
      mock.module("../keptJoins", () => original);
    }
  });

  test("L3: a deletion's seam handed to new content beside it fails the pinned at-once seed", async () => {
    // The test-only break: a deletion's seam passes to the pending insertion
    // of new content beside it though a piece of the record it cut stands
    // beyond, so accepting the insertion afterwards joins its content with
    // the piece, which accepting everything at once keeps apart.
    const original = { ...keptJoinsModule };
    mock.module("../keptJoins", () => ({
      ...original,
      seamHandsOver: () => true,
    }));
    try {
      const result = await runDetails(
        atOnceLaw(new Map()),
        // The break is a counterexample on purpose: report nothing.
        propertyConfig({
          ...REMOVAL_SEAM_BESIDE_NEW_CONTENT,
          numRuns: 1,
          endOnFailure: true,
          reporter: () => undefined,
        }),
      );
      expect(result.failed).toBe(true);
    } finally {
      mock.module("../keptJoins", () => original);
    }
  });

  test("L3: a removal's kept boundaries left off a piece already joined as deep fail the pinned two-batch seed", async () => {
    // The test-only break: a pending insertion facing a removal's seam,
    // whose join on that side is already as deep, takes nothing from it, so
    // the boundary the removal kept stays out of the insertion's piece when
    // the insertion is accepted afterwards.
    const original = { ...keptJoinsModule };
    mock.module("../keptJoins", () => ({
      ...original,
      handJoin: (options: Parameters<typeof original.handJoin>[0]) => {
        const { node, side, depth } = options;
        const handed = original.handJoin(options);
        return isTrackedWrapper(node) &&
          (node.resolutionJoins?.[side] ?? 0) >= depth
          ? { node: handed.node, takesKept: false }
          : handed;
      },
    }));
    try {
      const result = await runDetails(
        twoBatchesLaw(new Map()),
        // The break is a counterexample on purpose: report nothing.
        propertyConfig({
          ...KEPT_BOUNDARY_INTO_INSERTED_PIECE,
          numRuns: 1,
          endOnFailure: true,
          reporter: () => undefined,
        }),
      );
      expect(result.failed).toBe(true);
    } finally {
      mock.module("../keptJoins", () => original);
    }
  });

  test("L4: tracked operations and resolutions are undone exactly by their inverses", async () => {
    const law = (tally: Tally) =>
      fc.property(
        reviewDocumentArbitrary,
        opSeedArbitrary,
        fc.array(fc.boolean(), { minLength: 1, maxLength: 6 }),
        decisionArbitrary,
        (document, seed, picks, decision) => {
          const original = structuredClone(document);
          const op = trackedOpFor(document, seed);
          const applied = applyDocumentOp(document, op);
          expect(document).toStrictEqual(original);
          if (applied.isOk()) {
            count(tally, kindOf(op));
            expectRestores(applied.value, original);
          }
          const ids = drawIds(document, picks);
          const resolution = applyDocumentOp(
            document,
            resolveOp(ids, decision),
          );
          expect(document).toStrictEqual(original);
          if (resolution.isOk()) {
            count(tally, "resolved");
            expectRestores(resolution.value, original);
          } else {
            count(tally, `resolution ${resolution.error.reason}`);
          }
        },
      );
    await assertProperty(law(new Map()), {
      numRuns: NUM_RUNS,
      id: "L4: tracked operations and resolutions are undone exactly by their inverses",
    });
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), COVERAGE_RUNS, {
      map: ([document, seed, picks, decision], index) => [
        document,
        inTurn(seed, index),
        picks,
        decision,
      ],
    });
    expectEveryKindChecked(tally);
    expect(tally.get("resolved") ?? 0).toBeGreaterThan(COVERAGE_RUNS / 4);
  });

  test("L4: a run of tracked operations is undone exactly, in reverse and as a batch", async () => {
    const law = (tally: Tally) =>
      fc.property(
        reviewDocumentArbitrary,
        fc.array(opSeedArbitrary, { minLength: 2, maxLength: 6 }),
        (document, seeds) => {
          const original = structuredClone(document);
          let current = document;
          const ops: DocumentOp[] = [];
          const inverses: (readonly DocumentOp[])[] = [];
          for (const [index, seed] of seeds.entries()) {
            const op = trackedOpFor(current, seed, index);
            const applied = applyDocumentOp(current, op);
            if (applied.isErr()) continue;
            count(tally, kindOf(op));
            ops.push(op);
            inverses.push(applied.value.inverse);
            current = applied.value.document;
          }
          expect(applyAll(current, inverses.toReversed().flat())).toStrictEqual(
            original,
          );
          const batch = applyDocumentOps(document, ops);
          if (batch.isErr()) throw batch.error;
          expect(batch.value.document).toStrictEqual(current);
          expectRestores(batch.value, original);
        },
      );
    await assertProperty(law(new Map()), {
      numRuns: NUM_RUNS / 5,
      id: "L4: a run of tracked operations is undone exactly, in reverse and as a batch",
    });
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), RUN_COVERAGE_RUNS, {
      map: ([document, seeds], index) => [document, runInTurn(seeds, index)],
    });
    expectEveryKindChecked(tally);
  });

  test("L5: equal inputs give equal results", async () => {
    await assertProperty(
      fc.property(
        reviewDocumentArbitrary,
        opSeedArbitrary,
        fc.array(fc.boolean(), { minLength: 1, maxLength: 6 }),
        decisionArbitrary,
        (document, seed, picks, decision) => {
          for (const op of [
            trackedOpFor(document, seed),
            resolveOp(drawIds(document, picks), decision),
          ]) {
            // SAFETY: the operation is plain data; this is the journal's round trip.
            const replayed = JSON.parse(JSON.stringify(op)) as DocumentOp;
            const first = outcome(
              applyDocumentOp(structuredClone(document), op),
            );
            expect(outcome(applyDocumentOp(document, replayed))).toStrictEqual(
              first,
            );
            expect(
              outcome(applyDocumentOp(independentCopy(document), replayed)),
            ).toStrictEqual(first);
          }
        },
      ),
      { numRuns: NUM_RUNS, id: "L5: equal inputs give equal results" },
    );
  });

  test("L6: an operation touches only the paragraphs it names or resolves", async () => {
    await assertProperty(
      fc.property(
        reviewDocumentArbitrary,
        opSeedArbitrary,
        fc.array(fc.boolean(), { minLength: 1, maxLength: 6 }),
        decisionArbitrary,
        (document, seed, picks, decision) => {
          const ids = drawIds(document, picks);
          const cases: [DocumentOp, Set<string>][] = [];
          const op = trackedOpFor(document, seed);
          cases.push([op, namedParagraphs(op)]);
          const holding = new Set<string>();
          for (const location of storyParagraphs(document.package.document)) {
            const { paragraph } = location;
            const own = revisionIdsIn(paragraph);
            if (!ids.some((id) => own.has(id))) continue;
            holding.add(idKey(paragraph.paraId ?? ""));
            for (const { node } of leafSpans(paragraph.content)) {
              if (node.type === "footnoteRef") {
                const note = document.package.footnotes?.find(
                  ({ id }) => id === node.id,
                );
                for (const paragraphId of paragraphIdsIn(note?.content ?? []))
                  holding.add(idKey(paragraphId));
              }
              if (node.type === "endnoteRef") {
                const note = document.package.endnotes?.find(
                  ({ id }) => id === node.id,
                );
                for (const paragraphId of paragraphIdsIn(note?.content ?? []))
                  holding.add(idKey(paragraphId));
              }
            }
            const next = follower(document, paragraph.paraId ?? "");
            if (next !== undefined) holding.add(idKey(next.paraId ?? ""));
          }
          const resolutionOp = resolveOp(ids, decision);
          const planned = planRevisionResolution({
            document,
            op: resolutionOp,
            applyOps: applyDocumentOps,
          });
          if (planned.isOk())
            for (const { receiver } of planned.value.receiverEffects)
              holding.add(idKey(receiver.paraId ?? ""));
          cases.push([resolutionOp, holding]);
          for (const [candidate, named] of cases) {
            const applied = applyDocumentOp(document, candidate);
            if (applied.isErr()) continue;
            const touched = new Set(
              [
                ...applied.value.touched.modified,
                ...applied.value.touched.inserted,
                ...applied.value.touched.removed,
              ].map(idKey),
            );
            for (const id of touched) expect(named.has(id)).toBe(true);
            const after = new Map(
              storyParagraphs(applied.value.document.package.document).map(
                ({ paragraph }) => [idKey(paragraph.paraId ?? ""), paragraph],
              ),
            );
            for (const { paragraph } of storyParagraphs(
              document.package.document,
            )) {
              const key = idKey(paragraph.paraId ?? "");
              if (!touched.has(key)) expect(after.get(key)).toBe(paragraph);
            }
          }
        },
      ),
      {
        numRuns: NUM_RUNS,
        id: "L6: an operation touches only the paragraphs it names or resolves",
      },
    );
  });

  test("L7: no tracked operation marks a paragraph that ends its container", async () => {
    const law = (tally: Tally) =>
      fc.property(
        reviewDocumentArbitrary,
        opSeedArbitrary,
        (document, seed) => {
          expect(containerFinalMarks(document)).toEqual([]);
          const op = trackedOpFor(document, seed);
          const applied = applyDocumentOp(document, op);
          if (applied.isErr()) return;
          count(tally, kindOf(op));
          expect(containerFinalMarks(applied.value.document)).toEqual([]);
          expect(contractViolation(applied.value.document)).toBeUndefined();
          const existing = revisionIdsIn(document.package.document.content);
          expect(
            applied.value.revisions.filter((id) => existing.has(id)),
          ).toEqual([]);
        },
      );
    await assertProperty(law(new Map()), {
      numRuns: NUM_RUNS,
      id: "L7: no tracked operation marks a paragraph that ends its container",
    });
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), COVERAGE_RUNS, {
      map: ([document, seed], index) => [document, inTurn(seed, index)],
    });
    expectEveryKindChecked(tally);
  });

  test("resolving the same revisions again changes nothing", async () => {
    const law = (tally: Tally) =>
      fc.property(
        reviewDocumentArbitrary,
        fc.array(fc.boolean(), { minLength: 1, maxLength: 6 }),
        decisionArbitrary,
        (document, picks, decision) => {
          const ids = drawIds(document, picks);
          const once = applyDocumentOp(document, resolveOp(ids, decision));
          if (once.isErr()) {
            count(tally, "refused");
            return;
          }
          count(tally, "resolved");
          const remaining = storyRevisionIds(once.value.document);
          // A deferred join retains a physical id, never a second decision.
          const waiting = new Set<number>();
          for (const {
            paragraph: { pPrMark },
          } of storyParagraphs(once.value.document.package.document)) {
            if (
              pPrMark?.awaitsFollower ||
              pPrMark?.joinsPastTables === "awaitingTables"
            )
              waiting.add(pPrMark.info.id);
          }
          for (const id of ids) {
            if (waiting.has(id))
              expect(decision).toBe(REVISION_DECISIONS.ACCEPT);
            expect(remaining.has(id)).toBe(waiting.has(id));
          }
          for (const retry of Object.values(REVISION_DECISIONS)) {
            const twice = applyDocumentOp(
              once.value.document,
              resolveOp(ids, retry),
            );
            if (twice.isErr()) throw twice.error;
            expect(twice.value.document).toBe(once.value.document);
            expect(twice.value.inverse).toEqual([]);
          }
        },
      );
    await assertProperty(law(new Map()), {
      numRuns: NUM_RUNS,
      id: "resolving the same revisions again changes nothing",
    });
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), COVERAGE_RUNS);
    expect(tally.get("resolved") ?? 0).toBeGreaterThan(COVERAGE_RUNS / 4);
  });

  test("a tracked operation takes exactly the new ids revisionIdDemand counts", async () => {
    await assertProperty(
      fc.property(
        reviewDocumentArbitrary,
        opSeedArbitrary,
        (document, seed) => {
          const op = trackedOpFor(document, { ...seed, depth: 1 });
          const demand = revisionIdDemand(document, op);
          if (demand.isErr()) return;
          const base = 900_000;
          const withIds = (length: number): DocumentOp => ({
            ...op,
            newIds: {
              revision: Array.from({ length }, (_, index) => base + index),
              control: Array.from({ length: 64 }, (_, index) => base + index),
            },
          });
          expect(applyDocumentOp(document, withIds(demand.value)).isOk()).toBe(
            true,
          );
          if (demand.value > 0) {
            const short = applyDocumentOp(document, withIds(demand.value - 1));
            expect(short.isErr() && short.error.reason).toBe(
              DOCUMENT_OP_REFUSAL_REASONS.NEEDS_NEW_IDS,
            );
          }
        },
      ),
      {
        numRuns: NUM_RUNS / 5,
        id: "a tracked operation takes exactly the new ids revisionIdDemand counts",
      },
    );
  });

  test("a planned tracked deletion removes only the author's own insertions", async () => {
    const law = (tally: Tally) =>
      fc.property(
        reviewDocumentArbitrary,
        opSeedArbitrary,
        fc.boolean(),
        (source, seed, loadedComments) => {
          let document = source;
          if (loadedComments) {
            const first = source.package.document.content.at(0);
            if (first?.type !== "paragraph") return;
            const ownedId = 900_001;
            const content = [...source.package.document.content];
            content[0] = {
              ...first,
              content: [
                {
                  type: "commentRangeStart",
                  id: ownedId,
                  displacedByCustomXml: "prev",
                },
                ...first.content,
                {
                  type: "commentRangeEnd",
                  id: ownedId,
                  displacedByCustomXml: "next",
                },
                { type: "commentReference", id: ownedId },
              ],
            };
            const ids = new Set(
              content.flatMap((block) =>
                block.type === "paragraph"
                  ? leafSpans(block.content).flatMap(({ node }) =>
                      node.type === "commentRangeStart" ||
                      node.type === "commentRangeEnd" ||
                      node.type === "commentReference"
                        ? [node.id]
                        : [],
                    )
                  : [],
              ),
            );
            const used = new Set(paragraphIdsIn(source.package).map(idKey));
            let candidate = 0x60000000;
            const comments = [...ids].map((id) => {
              while (
                used.has(candidate.toString(16).toUpperCase().padStart(8, "0"))
              )
                candidate += 1;
              const paraId = (candidate++)
                .toString(16)
                .toUpperCase()
                .padStart(8, "0");
              const comment = {
                id,
                author: "Loaded reviewer",
                content: [
                  {
                    type: "paragraph" as const,
                    paraId,
                    content: [
                      {
                        type: "run" as const,
                        content: [
                          { type: "text" as const, text: "reviewer text" },
                        ],
                      },
                    ],
                  },
                ],
                preserved: {
                  children: [
                    { index: 0, xml: '<opaque xmlns="urn:fixture"/>' },
                  ],
                },
              };
              Reflect.set(comment, "done", undefined);
              return comment;
            });
            document = {
              ...source,
              package: {
                ...source.package,
                document: {
                  ...withBodyContent(source.package.document, content),
                  comments,
                },
              },
            };
          }
          const op = trackedOpFor(document, { ...seed, kind: 2 });
          if (
            op.type !== DOCUMENT_OP_TYPES.DELETE_RANGE ||
            op.revision === undefined
          )
            return;
          const plan = planTrackedDeletion(document, {
            from: op.from,
            to: op.to,
            revision: op.revision,
            newIds: {
              revision: Array.from(
                { length: 64 },
                (_, index) => 700_000 + index,
              ),
            },
          });
          if (plan.isErr()) {
            count(tally, "refused");
            return;
          }
          const applied = applyDocumentOps(document, plan.value);
          if (applied.isErr()) throw applied.error;
          count(tally, plan.value.length > 1 ? "several" : "one");
          expect(
            applied.value.document.package.document.comments,
          ).toStrictEqual(document.package.document.comments);
          if (loadedComments) count(tally, "loaded-comments");
          const baseline = new Set(packageIdentityKeys(document.package));
          const reported = new Set(
            applied.value.revisions.map(
              (id) => `${IDENTITY_SPACES.REVISION}:${id}`,
            ),
          );
          const freshSplitIds = packageIdentityKeys(
            applied.value.document.package,
          ).filter(
            (key) =>
              key.startsWith(`${IDENTITY_SPACES.REVISION}:`) &&
              !baseline.has(key) &&
              !reported.has(key),
          );
          if (freshSplitIds.length > 0) {
            const plannedPool = new Set(
              plan.value.flatMap((planned) =>
                "newIds" in planned
                  ? (planned.newIds?.revision ?? []).map(
                      (id) => `${IDENTITY_SPACES.REVISION}:${id}`,
                    )
                  : [],
              ),
            );
            for (const key of freshSplitIds)
              expect(plannedPool.has(key)).toBe(true);
            count(tally, "fresh-split");
          }
          const paragraph = paragraphById(document, op.from.blockId);
          if (paragraph === undefined) return;
          const text = paragraphLogicalText(paragraph);
          const from = {
            offset: op.from.offset,
            zeroWidthBefore: op.from.zeroWidthBefore ?? Number.MAX_SAFE_INTEGER,
          };
          const to = {
            offset: op.to.offset,
            zeroWidthBefore: op.to.zeroWidthBefore ?? 0,
          };
          const own = new Set<number>();
          for (const span of leavesBetween(paragraph, from, to)) {
            const removed = span.ancestors.some(
              (ancestor) =>
                ancestor.type === "deletion" || ancestor.type === "moveFrom",
            );
            const mine = span.ancestors.some(
              (ancestor) =>
                isAddedRevision(ancestor) &&
                isTrackedWrapper(ancestor) &&
                ancestor.info.author === op.revision?.author,
            );
            if (removed || !mine || isCommentAnchor(span.node)) continue;
            const start = Math.max(span.before.offset, op.from.offset);
            const end = Math.min(span.after.offset, op.to.offset);
            for (let unit = start; unit < end; unit += 1) own.add(unit);
          }
          const expected = Array.from({ length: text.length }, (_, unit) =>
            own.has(unit) ? "" : text.charAt(unit),
          ).join("");
          const after = paragraphById(applied.value.document, op.from.blockId);
          expect(
            after === undefined ? undefined : paragraphLogicalText(after),
          ).toBe(expected);
          const anchors = (items: Paragraph["content"]) =>
            leafSpans(items)
              .filter(({ node }) => isCommentAnchor(node))
              .map(({ node }) => node);
          expect(anchors(after?.content ?? [])).toStrictEqual(
            anchors(paragraph.content),
          );
          // Rejecting what the plan recorded leaves only the retraction.
          const retracted = applyAll(
            document,
            plan.value.filter(
              (planned) =>
                planned.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
                planned.revision === undefined,
            ),
          );
          expectEquivalent(
            resolved(
              applied.value.document,
              applied.value.revisions,
              REVISION_DECISIONS.REJECT,
            ),
            retracted,
          );
        },
      );
    await assertProperty(law(new Map()), {
      numRuns: NUM_RUNS / 5,
      id: "a planned tracked deletion removes only the author's own insertions",
    });
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), COVERAGE_RUNS, {
      map: ([source, seed, loadedComments], index) => [
        source,
        inTurn(seed, index),
        loadedComments,
      ],
    });
    expect(tally.get("one") ?? 0).toBeGreaterThan(0);
    expect(tally.get("fresh-split") ?? 0).toBeGreaterThan(0);
    expect(tally.get("loaded-comments") ?? 0).toBeGreaterThan(0);
  });

  test("L3: containers cut or emptied beside every kind of range marker resolve identically in every order", async () => {
    type RangeMarker = Hyperlink["children"][number];
    const firstMarkers: readonly RangeMarker[] = [
      { type: "bookmarkStart", id: 1, name: "_M" },
      { type: "bookmarkEnd", id: 1 },
      { type: "commentRangeStart", id: 7 },
      { type: "commentRangeEnd", id: 7 },
      { type: "moveFromRangeStart", id: 2, name: "moveFrom2", author: "A" },
      { type: "moveFromRangeEnd", id: 2 },
      { type: "moveToRangeStart", id: 1, name: "move1", author: "A" },
      { type: "moveToRangeEnd", id: 1 },
    ];
    // Bare top-level comment range endpoints are refused by tracked
    // `insertContent` (`DEPENDENT_RECORDS`); they enter inside a container
    // (as `firstMarker` does via `wrappedMarker`).
    const secondMarkers: readonly ParagraphContent[] = [
      { type: "bookmarkStart", id: 3, name: "_M2" },
      { type: "bookmarkEnd", id: 3 },
      { type: "moveFromRangeStart", id: 4, name: "moveFrom4", author: "A" },
      { type: "moveFromRangeEnd", id: 4 },
      { type: "moveToRangeStart", id: 5, name: "move5", author: "A" },
      { type: "moveToRangeEnd", id: 5 },
    ];
    const standingKinds = [
      "inlineSdt",
      "hyperlink",
      "bidi",
      "smartTag",
      "simpleField",
      "complexField",
    ] as const;
    const wrapperKinds = [
      "hyperlink",
      "bidi",
      "smartTag",
      "inlineSdt",
    ] as const;
    const thirdOps = [
      "insertBetween",
      "emptyContainer",
      "cutContainer",
      "chainedJoin",
      "markerOnly",
    ] as const;
    const positions = ["before", "after"] as const;
    const decisionModes = [
      "allReject",
      "allAccept",
      "rejectTwoAcceptThird",
    ] as const;

    const wrapStanding = (
      kind: (typeof standingKinds)[number],
      run: Run,
      sdtId: number,
    ): ParagraphContent => {
      switch (kind) {
        case "inlineSdt":
          return {
            type: "inlineSdt",
            properties: { sdtType: "richText", id: sdtId, tag: "clause" },
            content: [run],
          };
        case "hyperlink":
          return {
            type: "hyperlink",
            rId: "rId9",
            href: "https://example.org",
            children: [run],
          };
        case "bidi":
          return {
            type: "inlineWrapper",
            kind: "bidi",
            control: "embedding",
            content: [run],
          };
        case "smartTag":
          return {
            type: "inlineWrapper",
            kind: "smartTag",
            element: "date",
            content: [run],
          };
        case "simpleField":
          return {
            type: "simpleField",
            instruction: "DATE",
            fieldType: "DATE",
            content: [run],
          };
        case "complexField":
          return {
            type: "complexField",
            instruction: "DATE",
            fieldType: "DATE",
            fieldCode: [
              { type: "run", content: [{ type: "instrText", text: " DATE " }] },
            ],
            fieldResult: [run],
          };
      }
    };
    const wrapMarker = (
      kind: (typeof wrapperKinds)[number],
      marker: RangeMarker,
      sdtId: number,
    ): ParagraphContent => {
      switch (kind) {
        case "inlineSdt":
          return {
            type: "inlineSdt",
            properties: { sdtType: "richText", id: sdtId, tag: "clause" },
            content: [marker],
          };
        case "hyperlink":
          return {
            type: "hyperlink",
            rId: "rId9",
            href: "https://example.org",
            children: [marker],
          };
        case "bidi":
          return {
            type: "inlineWrapper",
            kind: "bidi",
            control: "embedding",
            content: [marker],
          };
        case "smartTag":
          return {
            type: "inlineWrapper",
            kind: "smartTag",
            element: "date",
            content: [marker],
          };
      }
    };

    const markersInsideContainers = (
      nodes: readonly InlineNode[],
      inside = false,
    ): InlineNode[] => {
      const found: InlineNode[] = [];
      for (const node of nodes) {
        const children = childNodes(node);
        if (children !== undefined) {
          const isContainer = !isTrackedWrapper(node) && node.type !== "run";
          found.push(
            ...markersInsideContainers(children, inside || isContainer),
          );
        } else if (
          inside &&
          (node.type === "bookmarkStart" ||
            node.type === "bookmarkEnd" ||
            node.type === "commentRangeStart" ||
            node.type === "commentRangeEnd" ||
            node.type === "moveFromRangeStart" ||
            node.type === "moveFromRangeEnd" ||
            node.type === "moveToRangeStart" ||
            node.type === "moveToRangeEnd")
        ) {
          found.push(node);
        }
      }
      return found;
    };

    const law = (tally: Tally) =>
      fc.property(
        fc.record({
          standingKind: fc.constantFrom(...standingKinds),
          wrapperKind: fc.constantFrom(...wrapperKinds),
          firstMarker: fc.constantFrom(...firstMarkers),
          secondMarker: fc.option(fc.constantFrom(...secondMarkers), {
            nil: undefined,
          }),
          standingPosition: fc.constantFrom(...positions),
          thirdOp: fc.constantFrom(...thirdOps),
          decisionMode: fc.constantFrom(...decisionModes),
        }),
        ({
          standingKind,
          wrapperKind,
          firstMarker,
          secondMarker,
          standingPosition,
          thirdOp,
          decisionMode,
        }) => {
          // `emptyContainer` deletes the sole character `"a"` (emptying the
          // container); `cutContainer` deletes `"a"` from `"ab"` (cutting the
          // container while leaving `"b"` inside).
          const standingText = thirdOp === "cutContainer" ? "ab" : "a";
          const standingContainer = wrapStanding(
            standingKind,
            { type: "run", content: [{ type: "text", text: standingText }] },
            1,
          );
          const initialParagraph: Paragraph = {
            type: "paragraph",
            paraId: "00000001",
            content: [standingContainer],
          };
          const initial: Document = {
            package: {
              document: {
                content: [initialParagraph],
                comments: [
                  {
                    id: 7,
                    author: "A",
                    content: [
                      { type: "paragraph", paraId: "7FFFFFF0", content: [] },
                    ],
                  },
                  {
                    id: 8,
                    author: "A",
                    content: [
                      { type: "paragraph", paraId: "7FFFFFF2", content: [] },
                    ],
                  },
                ],
              },
            },
          };
          const rev = (
            id: number,
            step: 0 | 1 | 2,
          ): { id: number; author: string; date: string } => ({
            id,
            author: "C",
            date: `2026-03-04T05:00:0${step}Z`,
          });
          const insertOffset =
            standingPosition === "after"
              ? 0
              : paragraphLength(initialParagraph);
          const wrappedMarker = wrapMarker(wrapperKind, firstMarker, 2);
          const insertedSlice: ParagraphContent[] = [
            wrappedMarker,
            { type: "run", content: [{ type: "text", text: "c" }] },
            ...(secondMarker === undefined ? [] : [secondMarker]),
          ];
          // `deleteStart` targets the first character inside `standingContainer`:
          // after op 0 (`"c"`) and op 1 (`"x"`), the container starts at offset 2
          // when it stands after the insertions, or offset 0 when it stands before.
          const deleteStart = standingPosition === "after" ? 2 : 0;
          // In `chainedJoin`, op 1 joins op 0 (`tab`) rather than `standingContainer`:
          // before `tab` when the container stands after, after `tab` when it stands before.
          const chainJoinOffset =
            standingPosition === "after" ? 0 : insertOffset + 1;
          let ops: DocumentOp[];
          if (thirdOp === "markerOnly") {
            ops = [
              {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: {
                  story: OP_STORIES.MAIN,
                  blockId: "00000001",
                  offset: insertOffset,
                },
                text: "xy",
                runProps: {},
                newIds: { revision: [10, 11, 12], control: [100, 101] },
                revision: rev(1, 0),
              },
              {
                type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
                at: {
                  story: OP_STORIES.MAIN,
                  blockId: "00000001",
                  offset: insertOffset + 1,
                },
                slice: {
                  content: [
                    isCommentAnchor(firstMarker)
                      ? (secondMarker ?? {
                          type: "bookmarkStart",
                          id: 3,
                          name: "_M2",
                        })
                      : firstMarker,
                  ],
                  openStart: 0,
                  openEnd: 0,
                },
                newIds: { revision: [20, 21, 22], control: [200, 201] },
                revision: rev(2, 1),
              },
              {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: {
                  story: OP_STORIES.MAIN,
                  blockId: "00000001",
                  offset: standingPosition === "after" ? 0 : insertOffset + 2,
                },
                text: "z",
                runProps: {},
                newIds: { revision: [30, 31, 32], control: [300, 301] },
                revision: rev(3, 2),
              },
            ];
          } else if (thirdOp === "chainedJoin") {
            ops = [
              {
                type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
                at: {
                  story: OP_STORIES.MAIN,
                  blockId: "00000001",
                  offset: insertOffset,
                },
                slice: {
                  content: [{ type: "run", content: [{ type: "tab" }] }],
                  openStart: 0,
                  openEnd: 0,
                },
                newIds: { revision: [10, 11, 12], control: [100, 101] },
                revision: rev(1, 0),
              },
              {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: {
                  story: OP_STORIES.MAIN,
                  blockId: "00000001",
                  offset: chainJoinOffset,
                },
                text: "xx",
                runProps: {},
                newIds: { revision: [20, 21, 22], control: [200, 201] },
                revision: rev(2, 1),
              },
              {
                type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
                at: {
                  story: OP_STORIES.MAIN,
                  blockId: "00000001",
                  offset: chainJoinOffset + 1,
                },
                slice: {
                  content: [
                    isCommentAnchor(firstMarker) ? wrappedMarker : firstMarker,
                  ],
                  openStart: 0,
                  openEnd: 0,
                },
                newIds: { revision: [30, 31, 32], control: [300, 301] },
                revision: rev(3, 2),
              },
            ];
          } else {
            ops = [
              {
                type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
                at: {
                  story: OP_STORIES.MAIN,
                  blockId: "00000001",
                  offset: insertOffset,
                },
                slice: {
                  content: insertedSlice,
                  openStart: 0,
                  openEnd: 0,
                },
                newIds: { revision: [10, 11, 12], control: [100, 101] },
                revision: rev(1, 0),
              },
              {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: {
                  story: OP_STORIES.MAIN,
                  blockId: "00000001",
                  offset: insertOffset,
                },
                text: "x",
                runProps: {},
                newIds: { revision: [20, 21, 22], control: [200, 201] },
                revision: rev(2, 1),
              },
              thirdOp === "insertBetween"
                ? {
                    type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                    at: {
                      story: OP_STORIES.MAIN,
                      blockId: "00000001",
                      offset: insertOffset + 1,
                    },
                    text: "y",
                    runProps: {},
                    newIds: {
                      revision: [30, 31, 32],
                      control: [300, 301],
                    },
                    revision: rev(3, 2),
                  }
                : {
                    type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                    from: {
                      story: OP_STORIES.MAIN,
                      blockId: "00000001",
                      offset: deleteStart,
                    },
                    to: {
                      story: OP_STORIES.MAIN,
                      blockId: "00000001",
                      offset: deleteStart + 1,
                    },
                    newIds: {
                      revision: [30, 31, 32],
                      control: [300, 301],
                    },
                    revision: rev(3, 2),
                  },
            ];
          }
          let current = initial;
          const stamps: RevisionStamp[] = [];
          for (const op of ops) {
            const applied = applyDocumentOp(current, op);
            if (applied.isErr()) throw applied.error;
            const stamp = stampOf(op);
            if (stamp === undefined)
              panic("Every generated operation carries a revision stamp.");
            stamps.push(stamp);
            current = applied.value.document;
          }
          expect(stamps.length).toBe(3);
          const perOp = stamps.map((stamp) => stampedIds(current, [stamp]));
          const [ids0, ids1, ids2] = perOp;
          if (ids0 === undefined || ids1 === undefined || ids2 === undefined)
            panic("Three operations produce three revision id sets.");
          expect(perOp.flat().length).toBeGreaterThan(0);
          count(tally, `container:${standingKind}`);
          count(tally, `marker:${firstMarker.type}`);
          count(tally, `thirdOp:${thirdOp}`);
          count(tally, `side:${standingPosition}`);
          count(tally, `decisionMode:${decisionMode}`);
          if (decisionMode === "rejectTwoAcceptThird") {
            // Mixed decision: reject [0, 1] as a 2-of-3 batch then accept [2],
            // compared against rejecting [0] then [1] then accepting [2] and
            // accepting [2] first then rejecting [0, 1].
            const batchTwo = resolved(
              resolved(current, [...ids0, ...ids1], REVISION_DECISIONS.REJECT),
              ids2,
              REVISION_DECISIONS.ACCEPT,
            );
            const expected = projectedWithCuts(batchTwo);
            expectSettled(batchTwo);
            const seq = resolved(
              resolved(
                resolved(current, ids0, REVISION_DECISIONS.REJECT),
                ids1,
                REVISION_DECISIONS.REJECT,
              ),
              ids2,
              REVISION_DECISIONS.ACCEPT,
            );
            assertExactModel(projectedWithCuts(seq), expected);
            expectSettled(seq);
            const acceptFirst = resolved(
              resolved(current, ids2, REVISION_DECISIONS.ACCEPT),
              [...ids0, ...ids1],
              REVISION_DECISIONS.REJECT,
            );
            assertExactModel(projectedWithCuts(acceptFirst), expected);
            expectSettled(acceptFirst);
            return;
          }
          const decision =
            decisionMode === "allReject"
              ? REVISION_DECISIONS.REJECT
              : REVISION_DECISIONS.ACCEPT;
          const atOnce = resolved(current, perOp.flat(), decision);
          const expected = projectedWithCuts(atOnce);
          expectSettled(atOnce);
          // Direct claim: a range marker that was in no container before the
          // operations is in none after rejecting them all.
          if (
            decision === REVISION_DECISIONS.REJECT &&
            thirdOp !== "markerOnly"
          ) {
            const finalParagraph = paragraphById(atOnce, "00000001");
            expect(
              markersInsideContainers(finalParagraph?.content ?? []),
            ).toStrictEqual([]);
          }
          // All 1+1+1 orders:
          foldEveryOrder({
            items: perOp,
            initial: current,
            step: (before, ids) => resolved(before, ids, decision),
            visit: (folded) => {
              assertExactModel(projectedWithCuts(folded), expected);
              expectSettled(folded);
            },
          });
          // All three 2-of-3 batch + 1 orders:
          for (const [pair, last] of [
            [[...ids0, ...ids1], ids2],
            [[...ids0, ...ids2], ids1],
            [[...ids1, ...ids2], ids0],
          ] as const) {
            const twoThenOne = resolved(
              resolved(current, pair, decision),
              last,
              decision,
            );
            assertExactModel(projectedWithCuts(twoThenOne), expected);
            expectSettled(twoThenOne);
          }
        },
      );
    await assertProperty(law(new Map()), {
      numRuns: NUM_RUNS / 5,
      id: "L3: containers cut or emptied beside every kind of range marker resolve identically in every order",
    });
    const tally: Tally = new Map();
    await checkCoverageSample(law(tally), 60);
    for (const kind of standingKinds)
      expect(tally.get(`container:${kind}`) ?? 0).toBeGreaterThan(0);
    for (const marker of firstMarkers)
      expect(tally.get(`marker:${marker.type}`) ?? 0).toBeGreaterThan(0);
    for (const op of thirdOps)
      expect(tally.get(`thirdOp:${op}`) ?? 0).toBeGreaterThan(0);
    for (const side of positions)
      expect(tally.get(`side:${side}`) ?? 0).toBeGreaterThan(0);
    for (const mode of decisionModes)
      expect(tally.get(`decisionMode:${mode}`) ?? 0).toBeGreaterThan(0);
  });

  test("L3: equal-date, undated loaded, one-sided and partial-batch joins preserve container boundaries", () => {
    const link = (text: string): Hyperlink => ({
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children: [{ type: "run", content: [{ type: "text", text }] }],
    });
    const docOf = (content: ParagraphContent[]): Document => ({
      package: {
        document: {
          content: [{ type: "paragraph", paraId: "00000001", content }],
        },
      },
    });
    // 1. Equal-date and undated loaded revisions never cap or retire a join
    // on date alone (both orders and undated without `resolutionJoins`).
    for (const equalSide of ["before", "after"] as const) {
      for (const loaded of [false, true]) {
        const insB: Insertion = loaded
          ? {
              type: "insertion",
              info: { id: 2, author: "B" },
              content: [
                { type: "run", content: [{ type: "text", text: "y" }] },
              ],
            }
          : {
              type: "insertion",
              info: { id: 2, author: "B", date: "2026-03-04T05:00:00Z" },
              content: [
                { type: "run", content: [{ type: "text", text: "y" }] },
              ],
              resolutionJoins: { before: 0, after: 0, remove: 0 },
            };
        const insA: Insertion = {
          type: "insertion",
          info: loaded
            ? { id: 1, author: "A" }
            : { id: 1, author: "A", date: "2026-03-04T05:00:00Z" },
          content: [link("x")],
          resolutionJoins: { before: 1, after: 1, remove: 0 },
        };
        const content: ParagraphContent[] =
          equalSide === "before"
            ? [link("a"), insB, insA, link("b")]
            : [link("a"), insA, insB, link("b")];
        const tracked = docOf(content);
        const rejBThenAccA = resolved(
          resolved(tracked, [2], REVISION_DECISIONS.REJECT),
          [1],
          REVISION_DECISIONS.ACCEPT,
        );
        const accAThenRejB = resolved(
          resolved(tracked, [1], REVISION_DECISIONS.ACCEPT),
          [2],
          REVISION_DECISIONS.REJECT,
        );
        if (!loaded)
          assertExactModel(
            projectedWithCuts(rejBThenAccA),
            projectedWithCuts(accAThenRejB),
          );
        // Accepting insA after rejecting insB must still rejoin the hyperlink.
        const para = paragraphById(rejBThenAccA, "00000001");
        expect(para?.content.length).toBe(1);
        expect(para?.content[0]?.type).toBe("hyperlink");
      }
    }
    // 2. One-sided kept-marker insertion into an earlier removed insertion
    // beside a container leaves the marker outside the container.
    const oneSided = docOf([
      link("a"),
      {
        type: "insertion",
        info: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
        content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
        resolutionJoins: { before: 0, after: 0, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
        content: [{ type: "bookmarkStart", id: 1, name: "_M" }],
        resolutionJoins: { before: 1, after: 0, remove: 0 },
      },
    ]);
    const oneSidedBatch = resolved(oneSided, [1, 2], REVISION_DECISIONS.REJECT);
    const oneSidedSeq = resolved(
      resolved(oneSided, [1], REVISION_DECISIONS.REJECT),
      [2],
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(
      projectedWithCuts(oneSidedBatch),
      projectedWithCuts(oneSidedSeq),
    );
    expect(paragraphById(oneSidedBatch, "00000001")?.content).toStrictEqual([
      link("a"),
      { type: "bookmarkStart", id: 1, name: "_M" },
    ]);
    // 3. Partial-batch rejection of [ins0, ins1] retires ins2's facing join
    // so accepting ins2 does not merge it into the adjacent hyperlink.
    const partial = docOf([
      link("a"),
      {
        type: "insertion",
        info: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
        content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
        resolutionJoins: { before: 0, after: 0, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
        content: [{ type: "run", content: [{ type: "text", text: "y" }] }],
        resolutionJoins: { before: 1, after: 0, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
        content: [link("z")],
        resolutionJoins: { before: 2, after: 0, remove: 0 },
      },
    ]);
    const partialBatch = resolved(
      resolved(partial, [1, 2], REVISION_DECISIONS.REJECT),
      [3],
      REVISION_DECISIONS.ACCEPT,
    );
    const partialSeq = resolved(
      resolved(
        resolved(partial, [1], REVISION_DECISIONS.REJECT),
        [2],
        REVISION_DECISIONS.REJECT,
      ),
      [3],
      REVISION_DECISIONS.ACCEPT,
    );
    assertExactModel(
      projectedWithCuts(partialBatch),
      projectedWithCuts(partialSeq),
    );
    expect(paragraphById(partialBatch, "00000001")?.content).toStrictEqual([
      link("a"),
      link("z"),
    ]);

    // Three-step removed chain: retiring one after the other subtracts one
    // level per neighbour (not the whole chain depth).
    const chain3 = docOf([
      link("a"),
      {
        type: "insertion",
        info: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
        content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
        resolutionJoins: { before: 1, after: 0, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
        content: [{ type: "run", content: [{ type: "text", text: "y" }] }],
        resolutionJoins: { before: 2, after: 0, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
        content: [{ type: "run", content: [{ type: "text", text: "z" }] }],
        resolutionJoins: { before: 3, after: 0, remove: 0 },
      },
      link("b"),
    ]);
    const chain3Batch = resolved(chain3, [1, 2, 3], REVISION_DECISIONS.REJECT);
    const chain3Seq = resolved(
      resolved(
        resolved(chain3, [1], REVISION_DECISIONS.REJECT),
        [2],
        REVISION_DECISIONS.REJECT,
      ),
      [3],
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(
      projectedWithCuts(chain3Batch),
      projectedWithCuts(chain3Seq),
    );

    // Standing joined insertion between two removed insertions blocks an
    // earlier removed insertion from capping a later one across it.
    const barrier = docOf([
      link("a"),
      {
        type: "insertion",
        info: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
        content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
        resolutionJoins: { before: 0, after: 0, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 2, author: "C", date: "2026-03-04T05:00:02Z" },
        content: [{ type: "run", content: [{ type: "text", text: "p" }] }],
        resolutionJoins: { before: 1, after: 0, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 3, author: "C", date: "2026-03-04T05:00:01Z" },
        content: [{ type: "run", content: [{ type: "text", text: "y" }] }],
        resolutionJoins: { before: 1, after: 0, remove: 0 },
      },
      link("b"),
    ]);
    const barrierBatch = resolved(barrier, [1, 3], REVISION_DECISIONS.REJECT);
    const barrierSeq = resolved(
      resolved(barrier, [1], REVISION_DECISIONS.REJECT),
      [3],
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(
      projectedWithCuts(barrierBatch),
      projectedWithCuts(barrierSeq),
    );

    // Review-3 case 1: undated loaded insertion retires a following dated
    // insertion's join just as retireFacingJoins("later") does one by one.
    let undatedDoc = docOf([
      link("a"),
      {
        type: "insertion",
        info: { id: 1, author: "A" },
        content: [link("x")],
      },
    ]);
    const applyMust = (doc: Document, op: DocumentOp): Document => {
      const next = applyDocumentOp(doc, op);
      if (next.isErr())
        throw new Error(`applyDocumentOp failed: ${next.error.message}`);
      return next.value.document;
    };
    const revIds = (base: number) => ({
      revision: [base, base + 1, base + 2, base + 3],
      control: [base + 50, base + 51],
    });
    undatedDoc = applyMust(undatedDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 2 },
      text: "y",
      runProps: {},
      newIds: revIds(200),
      revision: { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
    });
    undatedDoc = applyMust(undatedDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 3 },
      text: "zz",
      runProps: {},
      newIds: revIds(300),
      revision: { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
    });
    undatedDoc = applyMust(undatedDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 4 },
      slice: {
        content: [{ type: "bookmarkStart", id: 2, name: "_M" }],
        openStart: 0,
        openEnd: 0,
      },
      newIds: revIds(400),
      revision: { id: 4, author: "C", date: "2026-03-04T05:00:03Z" },
    });
    const undatedRest = stampedIds(undatedDoc, [
      { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
      { id: 4, author: "C", date: "2026-03-04T05:00:03Z" },
    ]);
    const undatedBatch = resolved(
      resolved(undatedDoc, [1, 2], REVISION_DECISIONS.REJECT),
      undatedRest,
      REVISION_DECISIONS.REJECT,
    );
    const undatedSeq = resolved(
      resolved(
        resolved(undatedDoc, [1], REVISION_DECISIONS.REJECT),
        [2],
        REVISION_DECISIONS.REJECT,
      ),
      undatedRest,
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(
      projectedWithCuts(undatedBatch),
      projectedWithCuts(undatedSeq),
    );
    expect(paragraphById(undatedBatch, "00000001")?.content).toStrictEqual([
      link("a"),
      { type: "bookmarkStart", id: 2, name: "_M" },
    ]);

    // Review-3 case 2: duplicate bookmark dropped by removedContentBoundaries
    // leaves kept.length === 0, so the insertion still retires its neighbour.
    let dupBmDoc = docOf([
      {
        type: "hyperlink",
        rId: "rId9",
        href: "https://example.org",
        children: [
          { type: "run", content: [{ type: "text", text: "a" }] },
          { type: "bookmarkStart", id: 1, name: "_Dup" },
        ],
      },
    ]);
    dupBmDoc = applyMust(dupBmDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 },
      slice: {
        content: [
          {
            type: "hyperlink",
            rId: "rId9",
            href: "https://example.org",
            children: [
              { type: "bookmarkStart", id: 1, name: "_Dup" },
              { type: "run", content: [{ type: "text", text: "x" }] },
            ],
          },
        ],
        openStart: 0,
        openEnd: 0,
      },
      newIds: revIds(100),
      revision: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
    });
    dupBmDoc = applyMust(dupBmDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 2 },
      text: "y",
      runProps: {},
      newIds: revIds(200),
      revision: { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
    });
    dupBmDoc = applyMust(dupBmDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 3 },
      text: "zz",
      runProps: {},
      newIds: revIds(300),
      revision: { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
    });
    dupBmDoc = applyMust(dupBmDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 4 },
      slice: {
        content: [{ type: "bookmarkStart", id: 2, name: "_M" }],
        openStart: 0,
        openEnd: 0,
      },
      newIds: revIds(400),
      revision: { id: 4, author: "C", date: "2026-03-04T05:00:03Z" },
    });
    const dupFirstTwo = stampedIds(dupBmDoc, [
      { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
      { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
    ]);
    const dupRest = stampedIds(dupBmDoc, [
      { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
      { id: 4, author: "C", date: "2026-03-04T05:00:03Z" },
    ]);
    const dupFirst = stampedIds(dupBmDoc, [
      { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
    ]);
    const dupSecond = stampedIds(dupBmDoc, [
      { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
    ]);
    const dupBatch = resolved(
      resolved(dupBmDoc, dupFirstTwo, REVISION_DECISIONS.REJECT),
      dupRest,
      REVISION_DECISIONS.REJECT,
    );
    const dupSeq = resolved(
      resolved(
        resolved(dupBmDoc, dupFirst, REVISION_DECISIONS.REJECT),
        dupSecond,
        REVISION_DECISIONS.REJECT,
      ),
      dupRest,
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(projectedWithCuts(dupBatch), projectedWithCuts(dupSeq));
    expect(paragraphById(dupBatch, "00000001")?.content).toStrictEqual([
      {
        type: "hyperlink",
        rId: "rId9",
        href: "https://example.org",
        children: [
          { type: "run", content: [{ type: "text", text: "a" }] },
          { type: "bookmarkStart", id: 1, name: "_Dup" },
        ],
      },
      { type: "bookmarkStart", id: 2, name: "_M" },
    ]);

    // Review-3 case 3: pending insertion that is not isBesideContent (remove: 1
    // or resolutionJoins: undefined) stops retirement across it, matching main.
    for (const midJoins of [
      { before: 0, after: 0, remove: 1 },
      undefined,
    ] as const) {
      const midDoc = docOf([
        link("a"),
        {
          type: "insertion",
          info: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
          content: [link("x")],
          resolutionJoins: { before: 0, after: 0, remove: 0 },
        },
        {
          type: "insertion",
          info: { id: 2, author: "C", date: "2026-03-04T05:00:02Z" },
          content: [link("p")],
          ...(midJoins === undefined ? {} : { resolutionJoins: midJoins }),
        },
        {
          type: "insertion",
          info: { id: 3, author: "C", date: "2026-03-04T05:00:01Z" },
          content: [link("y")],
          resolutionJoins: { before: 2, after: 0, remove: 0 },
        },
        {
          type: "insertion",
          info: { id: 4, author: "C", date: "2026-03-04T05:00:03Z" },
          content: [{ type: "bookmarkStart", id: 1, name: "_M" }],
          resolutionJoins: { before: 3, after: 0, remove: 0 },
        },
      ]);
      const midBatch = resolved(
        resolved(
          resolved(midDoc, [1, 3], REVISION_DECISIONS.REJECT),
          [2],
          REVISION_DECISIONS.ACCEPT,
        ),
        [4],
        REVISION_DECISIONS.REJECT,
      );
      const midSeq = resolved(
        resolved(
          resolved(
            resolved(midDoc, [1], REVISION_DECISIONS.REJECT),
            [3],
            REVISION_DECISIONS.REJECT,
          ),
          [2],
          REVISION_DECISIONS.ACCEPT,
        ),
        [4],
        REVISION_DECISIONS.REJECT,
      );
      assertExactModel(projectedWithCuts(midBatch), projectedWithCuts(midSeq));
    }

    // Pending P=(0,1,0) beside removed A=(0,0,0), B=(2,0,0) (P < A < B):
    // rejecting [A, B] together preserves B.before=1 through P.after and
    // retires P.after to 0, matching rejecting A then B and subsequent ACCEPT P.
    const facingDoc = docOf([
      {
        type: "insertion",
        info: { id: 1, author: "A", date: "2026-03-04T05:00:00Z" },
        content: [link("p")],
        resolutionJoins: { before: 0, after: 1, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 2, author: "A", date: "2026-03-04T05:00:01Z" },
        content: [link("a")],
        resolutionJoins: { before: 0, after: 0, remove: 0 },
      },
      {
        type: "insertion",
        info: { id: 3, author: "A", date: "2026-03-04T05:00:02Z" },
        content: [link("b")],
        resolutionJoins: { before: 2, after: 0, remove: 0 },
      },
      link("h"),
    ]);
    const facingBatch = resolved(facingDoc, [2, 3], REVISION_DECISIONS.REJECT);
    const facingSeq = resolved(
      resolved(facingDoc, [2], REVISION_DECISIONS.REJECT),
      [3],
      REVISION_DECISIONS.REJECT,
    );
    assertExactModel(
      projectedWithCuts(facingBatch),
      projectedWithCuts(facingSeq),
    );
    assertExactModel(
      projectedWithCuts(resolved(facingBatch, [1], REVISION_DECISIONS.ACCEPT)),
      projectedWithCuts(resolved(facingSeq, [1], REVISION_DECISIONS.ACCEPT)),
    );
    expect(
      paragraphById(
        resolved(facingBatch, [1], REVISION_DECISIONS.ACCEPT),
        "00000001",
      )?.content,
    ).toStrictEqual([link("p"), link("h")]);

    // Pinned 21aa0d58 (seed 498834141): marker-only insertion splitting a
    // joined insertion while a later insertion stands on the outer edge.
    let markerOnlyDoc = docOf([link("ab")]);
    markerOnlyDoc = applyMust(markerOnlyDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
      text: "xy",
      runProps: {},
      newIds: revIds(100),
      revision: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
    });
    markerOnlyDoc = applyMust(markerOnlyDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 },
      slice: {
        content: [{ type: "bookmarkStart", id: 11, name: "_B11" }],
        openStart: 0,
        openEnd: 0,
      },
      newIds: revIds(200),
      revision: { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
    });
    markerOnlyDoc = applyMust(markerOnlyDoc, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
      text: "x",
      runProps: {},
      newIds: revIds(300),
      revision: { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
    });
    const mIns1 = stampedIds(markerOnlyDoc, [
      { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
    ]);
    const mBm = stampedIds(markerOnlyDoc, [
      { id: 2, author: "C", date: "2026-03-04T05:00:01Z" },
    ]);
    const mIns3 = stampedIds(markerOnlyDoc, [
      { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
    ]);
    const mAllReject = resolved(
      markerOnlyDoc,
      [...mIns1, ...mBm, ...mIns3],
      REVISION_DECISIONS.REJECT,
    );
    const mBatch12 = resolved(
      markerOnlyDoc,
      [...mIns1, ...mBm],
      REVISION_DECISIONS.REJECT,
    );
    const mSeq1Then2 = resolved(
      resolved(markerOnlyDoc, mIns1, REVISION_DECISIONS.REJECT),
      mBm,
      REVISION_DECISIONS.REJECT,
    );
    const mSeq2Then1 = resolved(
      resolved(markerOnlyDoc, mBm, REVISION_DECISIONS.REJECT),
      mIns1,
      REVISION_DECISIONS.REJECT,
    );
    for (const mid of [mBatch12, mSeq1Then2, mSeq2Then1]) {
      assertExactModel(
        projectedWithCuts(resolved(mid, mIns3, REVISION_DECISIONS.REJECT)),
        projectedWithCuts(mAllReject),
      );
    }
    expect(paragraphById(mAllReject, "00000001")?.content).toStrictEqual([
      {
        type: "hyperlink",
        rId: "rId9",
        href: "https://example.org",
        children: [
          { type: "bookmarkStart", id: 11, name: "_B11" },
          { type: "run", content: [{ type: "text", text: "ab" }] },
        ],
      },
    ]);
    const mAccept3Ref = projectedWithCuts(
      resolved(mSeq2Then1, mIns3, REVISION_DECISIONS.ACCEPT),
    );
    for (const mid of [mBatch12, mSeq1Then2]) {
      assertExactModel(
        projectedWithCuts(resolved(mid, mIns3, REVISION_DECISIONS.ACCEPT)),
        mAccept3Ref,
      );
    }
  });
});

/** The paragraphs an operation names. */
const namedParagraphs = (op: DocumentOp): Set<string> => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.DELETE_BLOCKS:
      return new Set(op.blockIds.map(idKey));
    case DOCUMENT_OP_TYPES.INSERT_BLOCKS:
      return new Set([
        idKey(op.at.blockId),
        ...op.blocks.flatMap(({ paraId }) =>
          paraId === undefined ? [] : [idKey(paraId)],
        ),
      ]);
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
    case DOCUMENT_OP_TYPES.ADD_NOTE:
    case DOCUMENT_OP_TYPES.REMOVE_NOTE:
      return new Set([idKey(op.at.blockId)]);
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      return new Set([idKey(op.from.blockId), idKey(op.to.blockId)]);
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW:
    case DOCUMENT_OP_TYPES.REPLACE_INLINE:
      return new Set([idKey(op.blockId)]);
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK:
      return new Set([idKey(op.at.blockId), idKey(op.newBlockId)]);
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS:
      return new Set([idKey(op.blockId), idKey(op.nextBlockId)]);
    case DOCUMENT_OP_TYPES.REPLACE_BLOCKS:
      return new Set(
        [...op.expected, ...op.blocks].flatMap(({ paraId }) =>
          paraId === undefined ? [] : [idKey(paraId)],
        ),
      );
    case DOCUMENT_OP_TYPES.INSERT_TABLE:
      return new Set([
        idKey(op.at.blockId),
        ...paragraphIdsIn(op.table).map(idKey),
      ]);
    case DOCUMENT_OP_TYPES.DELETE_TABLE:
      return new Set([
        idKey(op.blockId),
        ...paragraphIdsIn(op.expected ?? []).map(idKey),
      ]);
    case DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS:
      return new Set([
        idKey(op.blockId),
        ...paragraphIdsIn([op.expected, op.blocks]).map(idKey),
      ]);
    case DOCUMENT_OP_TYPES.INSERT_ROW:
      return new Set([idKey(op.blockId), ...paragraphIdsIn(op.row).map(idKey)]);
    case DOCUMENT_OP_TYPES.DELETE_ROW:
      return new Set([
        idKey(op.blockId),
        ...paragraphIdsIn(op.expected ?? []).map(idKey),
      ]);
    case DOCUMENT_OP_TYPES.SET_TABLE_ROWS:
      return new Set([
        idKey(op.blockId),
        ...paragraphIdsIn([op.expected, op.rows]).map(idKey),
      ]);
    case DOCUMENT_OP_TYPES.RESOLVE_REVISION:
      return new Set();
    case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
    case DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT:
    case DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION:
    case DOCUMENT_OP_TYPES.DELETE_COMMENT:
    case DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE:
    case DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
    case DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS:
      return new Set();
    default: {
      const unreachable: never = op;
      return unreachable;
    }
  }
};
