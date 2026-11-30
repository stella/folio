import type { Mark, Node as PMNode } from "prosemirror-model";
import type { EditorState, Transaction } from "prosemirror-state";

import type { FolioRevisionStamp } from "../ai-edits/applyTypes";
import { sourceDocumentOf, styleResolverOf } from "../ai-edits/snapshot";
import type { FolioAIEditSnapshot } from "../ai-edits/types";
import { addTrackedDeletionMark } from "../prosemirror/addTrackedDeletionMark";
import {
  expectHyperlinkMarkAttrs,
  expectRunPropertyChangeMarkAttrs,
  expectTableCellAttrs,
  expectTableRowAttrs,
} from "../prosemirror/attrs";
import { HYPHEN_ELEMENT_MARK_NAME } from "../prosemirror/conversion/hyphenTextCarriers";
import { getDocumentStyleResolver } from "../prosemirror/plugins/documentStyleState";
import {
  applyMarksToRunFormattingRepresentation,
  expandRunFormattingCarrier,
  type RunFormattingCarrier,
  type RunFormattingCarrierRepresentation,
  runFormattingCarrierReviewText,
} from "../prosemirror/runFormattingInlineCarriers";
import {
  readAuthoredRunFormatting,
  reconcileRunFormattingMarks,
} from "../prosemirror/runFormattingReconciliation";
import {
  nearestParagraphRunStyleContext,
  type RunStyleResolver,
} from "../prosemirror/runStyleFormatting";
import { isTableCellRetainedInReviewView } from "../prosemirror/tableCellRevisionVisibility";
import type { RunPropertyChange, TextFormatting } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";

export type InlineProvenanceTargetOptions = {
  targetSnapshot: FolioAIEditSnapshot;
  revisionStamp: FolioRevisionStamp;
  /** First id reserved for this comparison, before other planned operations allocated ids. */
  originalRevisionIdSeed: number;
  maxRanges: number;
};

export type MatchInlineProvenanceOptions = InlineProvenanceTargetOptions & {
  state: EditorState;
  author: string;
};

export type MatchInlineProvenanceResult =
  | {
      status: "matched";
      transaction: Transaction;
      nextRevisionId: number;
      changedTargetBlockIds: readonly string[];
      rangeCount: number;
    }
  | { status: "unalignable" }
  | { status: "budget-exceeded" };

type InlineCarrier = {
  carrier: RunFormattingCarrier;
  paragraph: PMNode | null;
  text: string;
  targetBlockId: string | undefined;
};

type CarrierRepresentation = RunFormattingCarrierRepresentation & {
  from: number;
  to: number;
  /** The nearest enclosing paragraph, which the run's style context comes from. */
  paragraph: PMNode | null;
};

type MatchedRepresentation = {
  live: CarrierRepresentation;
  target: CarrierRepresentation;
  targetBlockId: string;
};

/** A matched stretch whose run formatting or link the comparison changes. */
export type PlannedInlineProvenance = MatchedRepresentation & {
  formatting: TextFormatting;
  previousFormatting: TextFormatting;
  inserted: boolean;
  propertyChange: Mark | undefined;
  hyperlinkChange: "unchanged" | "replace";
  /**
   * Whether the stretch is written as `w:softHyphen` / `w:noBreakHyphen` on
   * one side and as the same character inside `w:t` on the other.
   */
  representationChange: boolean;
};

const isDeleted = (carrier: RunFormattingCarrier): boolean =>
  carrier.representations.some(({ node }) =>
    node.marks.some(({ type }) => type.name === "deletion"),
  );

const hyperlinkOf = (node: PMNode): Mark | undefined =>
  node.marks.find(({ type }) => type.name === "hyperlink");

/**
 * The link a run carries, as the model writes a new one: its destination and
 * tooltip, which are what a comparison compares.
 */
export const hyperlinkLinkOf = (
  node: PMNode,
): { href: string; tooltip?: string } | undefined => {
  const mark = hyperlinkOf(node);
  if (!mark) return undefined;
  const { href, tooltip } = expectHyperlinkMarkAttrs(mark);
  return tooltip === undefined ? { href } : { href, tooltip };
};

const hyperlinkIdentity = (node: PMNode): string => {
  const mark = hyperlinkOf(node);
  if (!mark) return "null";
  const { href, tooltip } = expectHyperlinkMarkAttrs(mark);
  return canonicalJson({ href, tooltip });
};

export const hyphenElementOf = (node: PMNode): Mark | undefined =>
  node.marks.find(({ type }) => type.name === HYPHEN_ELEMENT_MARK_NAME);

/**
 * Whether two aligned text stretches disagree on carrying a hyphen element.
 * The character is the same either way, so only the mark says which one the
 * package writes.
 */
const hyphenElementDiffers = (live: PMNode, target: PMNode): boolean =>
  live.isText &&
  (hyphenElementOf(live) === undefined) !==
    (hyphenElementOf(target) === undefined);

/** `marks` with the target stretch's hyphen element, or without one. */
const withHyphenElementOf = (
  target: PMNode,
  marks: readonly Mark[],
  schema: PMNode["type"]["schema"],
): readonly Mark[] => {
  const type = schema.marks[HYPHEN_ELEMENT_MARK_NAME];
  if (!type) return marks;
  const withoutElement = type.removeFromSet(marks);
  const element = hyphenElementOf(target);
  return element
    ? type.create(element.attrs).addToSet(withoutElement)
    : withoutElement;
};

const isInserted = (node: PMNode): boolean =>
  node.marks.some(({ type }) => type.name === "insertion");

/** A tab or line break, which a link is written again over as its own run. */
export const isLinkableControl = (node: PMNode): boolean =>
  node.type.name === "tab" || node.type.name === "hardBreak";

const carrierRepresentations = ({
  carrier,
  paragraph,
}: InlineCarrier): CarrierRepresentation[] =>
  carrier.representations.map((representation) => ({
    ...representation,
    from: representation.position,
    to: representation.position + representation.node.nodeSize,
    paragraph,
  }));

const targetBlockIdLookup = (anchors: FolioAIEditSnapshot["anchors"]) => {
  const ordered = Object.values(anchors).toSorted(
    (left, right) => left.from - right.from || left.to - right.to,
  );
  const active: (typeof ordered)[number][] = [];
  let nextAnchor = 0;

  return ({
    position,
    nodeSize,
  }: {
    position: number;
    nodeSize: number;
  }): string | undefined => {
    while (nextAnchor < ordered.length) {
      const anchor = ordered.at(nextAnchor);
      if (!anchor || anchor.from > position) break;
      active.push(anchor);
      nextAnchor++;
    }
    const end = position + nodeSize;
    let owner: (typeof ordered)[number] | undefined;
    for (let index = active.length - 1; index >= 0; index--) {
      const anchor = active[index];
      if (!anchor) {
        continue;
      }
      if (anchor.to < end) {
        active.splice(index, 1);
        continue;
      }
      if (
        anchor.from <= position &&
        end <= anchor.to &&
        (owner === undefined || anchor.to - anchor.from < owner.to - owner.from)
      ) {
        owner = anchor;
      }
    }
    return owner?.id;
  };
};

const collectCarriers = ({
  doc,
  targetSnapshot,
}: {
  doc: PMNode;
  targetSnapshot?: FolioAIEditSnapshot;
}): InlineCarrier[] | null => {
  const carriers: InlineCarrier[] = [];
  const targetBlockIdAt = targetSnapshot
    ? targetBlockIdLookup(targetSnapshot.anchors)
    : undefined;
  let unanchoredTargetCarrier = false;
  const removedRowCells = new Set<number>();
  // The walk visits every ancestor before its descendants, so the paragraphs
  // still open at a position are exactly its paragraph ancestors. Recording the
  // nearest one here spares a `doc.resolve` per run later, which re-descends
  // from the root and made the provenance pass O(runs x blocks).
  const openParagraphs: { node: PMNode; end: number }[] = [];
  doc.descendants((node, position) => {
    while (
      (openParagraphs.at(-1)?.end ?? Number.POSITIVE_INFINITY) <= position
    ) {
      openParagraphs.pop();
    }
    if (node.type.name === "paragraph") {
      openParagraphs.push({ node, end: position + node.nodeSize });
    }
    if (node.type.name === "table" && node.childCount > 0) {
      let retainedRows = node.childCount;
      const removedRows: { row: PMNode; start: number; index: number }[] = [];
      node.forEach((row, offset, index) => {
        if (expectTableRowAttrs(row).trDel != null) {
          retainedRows--;
          removedRows.push({ row, start: position + 1 + offset, index });
        }
      });
      if (retainedRows === 0) return false;
      let nextRetained = node.childCount;
      for (const { row, start, index } of removedRows.reverse()) {
        // Consecutive deleted rows hand an existing vertical merge to the
        // first surviving row inside its span.
        if (
          index + 1 < nextRetained &&
          expectTableRowAttrs(node.child(index + 1)).trDel == null
        )
          nextRetained = index + 1;
        const firstSurvivingRow = nextRetained;
        row.forEach((cell, offset) => {
          if (index + expectTableCellAttrs(cell).rowspan <= firstSurvivingRow)
            removedRowCells.add(start + 1 + offset);
        });
      }
    }
    if (removedRowCells.has(position)) return false;
    if (
      (node.type.name === "tableCell" || node.type.name === "tableHeader") &&
      !isTableCellRetainedInReviewView(
        expectTableCellAttrs(node).cellMarker?.kind,
        "final",
      )
    ) {
      return false;
    }
    if (!node.isInline) {
      return true;
    }
    const carrier = expandRunFormattingCarrier(node, position);
    if (!carrier) {
      return !node.isAtom;
    }
    if (isDeleted(carrier)) {
      return false;
    }
    const targetBlockId = targetBlockIdAt?.({
      position,
      nodeSize: node.nodeSize,
    });
    if (targetSnapshot && targetBlockId === undefined) {
      unanchoredTargetCarrier = true;
      return false;
    }
    carriers.push({
      carrier,
      paragraph: openParagraphs.at(-1)?.node ?? null,
      text: runFormattingCarrierReviewText(carrier),
      targetBlockId,
    });
    return false;
  });
  return unanchoredTargetCarrier ? null : carriers;
};

const sameCarrierShape = (
  left: InlineCarrier,
  right: InlineCarrier,
): boolean => {
  if (
    left.carrier.disposition !== right.carrier.disposition ||
    left.text !== right.text
  ) {
    return false;
  }
  const leftRepresentations = left.carrier.representations;
  const rightRepresentations = right.carrier.representations;
  return (
    leftRepresentations.length === rightRepresentations.length &&
    leftRepresentations.every((representation, index) => {
      const target = rightRepresentations.at(index);
      return (
        target !== undefined &&
        representation.role === target.role &&
        representation.node.type === target.node.type
      );
    })
  );
};

/**
 * Match whole formatting carriers while permitting only text runs to be cut at
 * UTF-16 boundaries. Non-text carriers are serialization atoms and therefore
 * must line up exactly on both sides.
 */
const matchCarrierStreams = ({
  live,
  target,
}: {
  live: readonly InlineCarrier[];
  target: readonly InlineCarrier[];
}): MatchedRepresentation[] | null => {
  const matched: MatchedRepresentation[] = [];
  let liveIndex = 0;
  let targetIndex = 0;
  let liveOffset = 0;
  let targetOffset = 0;

  while (liveIndex < live.length || targetIndex < target.length) {
    const liveCarrier = live.at(liveIndex);
    const targetCarrier = target.at(targetIndex);
    if (
      !liveCarrier ||
      !targetCarrier ||
      targetCarrier.targetBlockId === undefined
    ) {
      return null;
    }
    const liveText = liveCarrier.text.slice(liveOffset);
    const targetText = targetCarrier.text.slice(targetOffset);
    const liveIsText = liveCarrier.carrier.disposition === "text-run";
    const targetIsText = targetCarrier.carrier.disposition === "text-run";

    if (!liveIsText || !targetIsText) {
      if (
        liveOffset !== 0 ||
        targetOffset !== 0 ||
        !sameCarrierShape(liveCarrier, targetCarrier)
      ) {
        return null;
      }
      const liveRepresentations = carrierRepresentations(liveCarrier);
      const targetRepresentations = carrierRepresentations(targetCarrier);
      for (const [index, liveRepresentation] of liveRepresentations.entries()) {
        const targetRepresentation = targetRepresentations.at(index);
        if (!targetRepresentation) {
          return null;
        }
        matched.push({
          live: liveRepresentation,
          target: targetRepresentation,
          targetBlockId: targetCarrier.targetBlockId,
        });
      }
      liveIndex++;
      targetIndex++;
      continue;
    }

    const sharedLength = Math.min(liveText.length, targetText.length);
    if (
      sharedLength === 0 ||
      liveText.slice(0, sharedLength) !== targetText.slice(0, sharedLength)
    ) {
      return null;
    }
    const liveRepresentation = carrierRepresentations(liveCarrier).at(0);
    const targetRepresentation = carrierRepresentations(targetCarrier).at(0);
    if (!liveRepresentation || !targetRepresentation) {
      return null;
    }
    matched.push({
      live: {
        ...liveRepresentation,
        from: liveRepresentation.from + liveOffset,
        to: liveRepresentation.from + liveOffset + sharedLength,
      },
      target: {
        ...targetRepresentation,
        from: targetRepresentation.from + targetOffset,
        to: targetRepresentation.from + targetOffset + sharedLength,
      },
      targetBlockId: targetCarrier.targetBlockId,
    });
    liveOffset += sharedLength;
    targetOffset += sharedLength;
    if (liveOffset === liveCarrier.text.length) {
      liveIndex++;
      liveOffset = 0;
    }
    if (targetOffset === targetCarrier.text.length) {
      targetIndex++;
      targetOffset = 0;
    }
  }
  return matched;
};

const authoredFormattingAt = ({
  representation,
  styleResolver,
}: {
  representation: CarrierRepresentation;
  styleResolver: RunStyleResolver | null;
}): TextFormatting =>
  readAuthoredRunFormatting({
    context: nearestParagraphRunStyleContext(
      representation.paragraph,
      styleResolver,
    ),
    marks: representation.node.marks,
    styleResolver,
  });

const changeWithCurrentFormatting = ({
  change,
  formatting,
}: {
  change: RunPropertyChange;
  formatting: TextFormatting;
}): RunPropertyChange => ({ ...change, currentFormatting: formatting });

export type PlanInlineProvenanceOptions = Omit<
  InlineProvenanceTargetOptions,
  "revisionStamp"
> & { state: EditorState };

export type PlanInlineProvenanceResult =
  | { status: "planned"; changes: readonly PlannedInlineProvenance[] }
  | { status: "unalignable" }
  | { status: "budget-exceeded" };

/**
 * The run formatting and link changes that make the reviewed story's text
 * read as the revised story's, once the comparison plan has aligned text.
 * Every stream, revision-slot, and range-budget check runs here, before
 * anything is written.
 */
export const planInlineProvenance = ({
  state,
  targetSnapshot,
  originalRevisionIdSeed,
  maxRanges,
}: PlanInlineProvenanceOptions): PlanInlineProvenanceResult => {
  const targetStyleResolver = styleResolverOf(targetSnapshot);
  if (!Number.isSafeInteger(maxRanges) || maxRanges < 0) {
    return { status: "budget-exceeded" };
  }
  const targetDocument = sourceDocumentOf(targetSnapshot);
  const liveCarriers = collectCarriers({ doc: state.doc });
  const targetCarriers = collectCarriers({
    doc: targetDocument,
    targetSnapshot,
  });
  if (!liveCarriers || !targetCarriers) {
    return { status: "unalignable" };
  }
  const matched = matchCarrierStreams({
    live: liveCarriers,
    target: targetCarriers,
  });
  if (!matched) {
    return { status: "unalignable" };
  }

  const propertyChangeType = state.schema.marks["runPropertyChange"];
  const liveStyleResolver = getDocumentStyleResolver(state);
  const planned: PlannedInlineProvenance[] = [];
  for (const segment of matched) {
    const liveFormatting = authoredFormattingAt({
      representation: segment.live,
      styleResolver: liveStyleResolver,
    });
    const targetFormatting = authoredFormattingAt({
      representation: segment.target,
      styleResolver: targetStyleResolver,
    });
    const hyperlinkChange =
      hyperlinkIdentity(segment.live.node) ===
      hyperlinkIdentity(segment.target.node)
        ? "unchanged"
        : "replace";
    const representationChange = hyphenElementDiffers(
      segment.live.node,
      segment.target.node,
    );
    // A link is written again over a stretch of text, or over a tab or a
    // line break, each struck and written again as its own run.
    if (
      hyperlinkChange === "replace" &&
      !segment.live.node.isText &&
      !isLinkableControl(segment.live.node)
    )
      return { status: "unalignable" };
    if (
      hyperlinkChange === "unchanged" &&
      !representationChange &&
      canonicalJson(liveFormatting) === canonicalJson(targetFormatting)
    ) {
      continue;
    }
    const existingPropertyChange = propertyChangeType
      ? segment.live.node.marks.find((mark) => mark.type === propertyChangeType)
      : undefined;
    const propertyChange =
      existingPropertyChange &&
      expectRunPropertyChangeMarkAttrs(existingPropertyChange).changes.length >
        0
        ? existingPropertyChange
        : undefined;
    if (
      propertyChange &&
      expectRunPropertyChangeMarkAttrs(propertyChange).changes.some(
        ({ info }) => info.id < originalRevisionIdSeed,
      )
    ) {
      return { status: "unalignable" };
    }
    if (!isInserted(segment.live.node) && !propertyChangeType) {
      return { status: "unalignable" };
    }
    planned.push({
      ...segment,
      formatting: targetFormatting,
      previousFormatting: liveFormatting,
      inserted: isInserted(segment.live.node),
      propertyChange,
      hyperlinkChange,
      representationChange,
    });
  }
  if (planned.length > maxRanges) {
    return { status: "budget-exceeded" };
  }
  return { status: "planned", changes: planned };
};

/**
 * Reconcile direct inline run formatting after the comparison plan has aligned
 * text, as one transaction on the reviewed story's editor state.
 */
export const matchInlineProvenance = ({
  state,
  targetSnapshot,
  revisionStamp,
  originalRevisionIdSeed,
  author,
  maxRanges,
}: MatchInlineProvenanceOptions): MatchInlineProvenanceResult => {
  const plan = planInlineProvenance({
    state,
    targetSnapshot,
    originalRevisionIdSeed,
    maxRanges,
  });
  if (plan.status !== "planned") return plan;
  const propertyChangeType = state.schema.marks["runPropertyChange"];
  const liveStyleResolver = getDocumentStyleResolver(state);
  const transaction = state.tr;
  let nextRevisionId = revisionStamp.idSeed;
  const changedTargetBlockIds = new Set<string>();
  for (const change of plan.changes.toReversed()) {
    const context = nearestParagraphRunStyleContext(
      change.live.paragraph,
      liveStyleResolver,
    );
    const formattingMarks = reconcileRunFormattingMarks({
      authoredFormatting: change.formatting,
      context,
      node: change.live.node,
      styleResolver: liveStyleResolver,
    });
    let marks = change.representationChange
      ? withHyphenElementOf(change.target.node, formattingMarks, state.schema)
      : formattingMarks;
    if (change.hyperlinkChange === "replace") {
      const hyperlinkType = state.schema.marks["hyperlink"];
      if (!hyperlinkType) return { status: "unalignable" };
      marks = hyperlinkType.removeFromSet(marks);
      const targetLink = hyperlinkOf(change.target.node);
      if (targetLink) {
        const { href, tooltip } = expectHyperlinkMarkAttrs(targetLink);
        marks = hyperlinkType.create({ href, tooltip }).addToSet(marks);
      }
    }
    // A link, or a hyphen written as an element rather than as text, is not a
    // run property a revision can record, so retained text is struck and
    // written again the way the revised document holds it.
    if (
      !change.inserted &&
      (change.hyperlinkChange === "replace" || change.representationChange)
    ) {
      const insertionType = state.schema.marks["insertion"];
      const deletionType = state.schema.marks["deletion"];
      if (!insertionType || !deletionType) return { status: "unalignable" };
      if (propertyChangeType) marks = propertyChangeType.removeFromSet(marks);
      marks = insertionType
        .create({
          revisionId: nextRevisionId++,
          author,
          date: revisionStamp.date,
        })
        .addToSet(marks);
      const rewritten = change.live.node.isText
        ? state.schema.text(
            state.doc.textBetween(change.live.from, change.live.to),
            marks,
          )
        : change.live.node.type.create(change.live.node.attrs, null, marks);
      addTrackedDeletionMark({
        insertionPolicy: "preserve-pending",
        tr: transaction,
        from: change.live.from,
        to: change.live.to,
        mark: deletionType.create({
          revisionId: nextRevisionId++,
          author,
          date: revisionStamp.date,
        }),
      });
      transaction.insert(change.live.to, rewritten);
      changedTargetBlockIds.add(change.targetBlockId);
      continue;
    }
    if (!change.inserted && propertyChangeType) {
      if (change.propertyChange) {
        const attrs = expectRunPropertyChangeMarkAttrs(change.propertyChange);
        marks = propertyChangeType
          .create({
            ...change.propertyChange.attrs,
            changes: attrs.changes.map((entry) =>
              changeWithCurrentFormatting({
                change: entry,
                formatting: change.formatting,
              }),
            ),
          })
          .addToSet(formattingMarks);
      } else {
        const propertyChange: RunPropertyChange = {
          type: "runPropertyChange",
          info: { id: nextRevisionId++, author, date: revisionStamp.date },
          ...(Object.keys(change.previousFormatting).length > 0
            ? { previousFormatting: change.previousFormatting }
            : {}),
        };
        marks = propertyChangeType
          .create({ changes: [propertyChange] })
          .addToSet(formattingMarks);
      }
    }
    applyMarksToRunFormattingRepresentation({
      tr: transaction,
      representation: change.live,
      marks,
    });
    changedTargetBlockIds.add(change.targetBlockId);
  }
  return {
    status: "matched",
    transaction,
    nextRevisionId,
    changedTargetBlockIds: [...changedTargetBlockIds],
    rangeCount: plan.changes.length,
  };
};

/** Compare full authored run-property provenance in two snapshot source documents. */
export const sameAuthoredInlineProvenance = (
  baseSnapshot: FolioAIEditSnapshot,
  targetSnapshot: FolioAIEditSnapshot,
): boolean => {
  const baseDocument = sourceDocumentOf(baseSnapshot);
  const targetDocument = sourceDocumentOf(targetSnapshot);
  const baseCarriers = collectCarriers({
    doc: baseDocument,
    targetSnapshot: baseSnapshot,
  });
  const targetCarriers = collectCarriers({
    doc: targetDocument,
    targetSnapshot,
  });
  if (!baseCarriers || !targetCarriers) {
    return false;
  }
  const matched = matchCarrierStreams({
    live: baseCarriers,
    target: targetCarriers,
  });
  if (!matched) {
    return false;
  }
  const baseStyleResolver = styleResolverOf(baseSnapshot);
  const targetStyleResolver = styleResolverOf(targetSnapshot);
  return matched.every(
    ({ live, target }) =>
      hyperlinkIdentity(live.node) === hyperlinkIdentity(target.node) &&
      !hyphenElementDiffers(live.node, target.node) &&
      canonicalJson(
        authoredFormattingAt({
          representation: live,
          styleResolver: baseStyleResolver,
        }),
      ) ===
        canonicalJson(
          authoredFormattingAt({
            representation: target,
            styleResolver: targetStyleResolver,
          }),
        ),
  );
};
