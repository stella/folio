import type { Node as PMNode } from "prosemirror-model";

import {
  DOCUMENT_OP_TYPES,
  type SetSectionEndpointOp,
} from "@stll/docx-core/ops";

import { sectionReferenceHistory } from "../docx/sectionReferenceHistory";
import { expectParagraphAttrs } from "../prosemirror/attrs";
import type {
  Document,
  Paragraph,
  ParagraphMarkChange,
  SectionProperties,
} from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";

export type SectionBoundaryPropertyChange = {
  position: number;
  current: SectionProperties;
  target: SectionProperties;
};

export type SectionBoundaryPropertiesComparison =
  | { status: "matched"; changes: readonly SectionBoundaryPropertyChange[] }
  | { status: "unalignable"; detail: string };

type BoundaryParagraph = {
  position: number;
  paraId: string | undefined;
  text: string;
  sectionProperties: SectionProperties | undefined;
};

type BoundaryChild =
  | { type: "paragraph"; paragraph: BoundaryParagraph }
  | { type: "other"; nodeType: string };

const withoutChangeHistory = (
  properties: SectionProperties,
): SectionProperties => {
  const { propertyChanges: _propertyChanges, ...result } = properties;
  return result;
};

const NOT_SECTION_TOPOLOGY: ReadonlySet<string> = new Set([
  "preservedBlock",
  "blockBookmarkBoundary",
  "blockCommentRangeBoundary",
  "blockMoveRangeBoundary",
]);

/*
 * Topology entries are the body's top-level blocks without range boundaries
 * and opaque blocks, so an entry index counts only paragraphs and tables.
 */
const describeChild = (child: BoundaryChild | undefined): string => {
  if (child === undefined) return "nothing";
  return child.type === "paragraph" ? "a paragraph" : `a ${child.nodeType}`;
};

/** Where two top-level block sequences first differ in kind, by name. */
const topologyDifference = (
  current: readonly BoundaryChild[],
  target: readonly BoundaryChild[],
): string => {
  const index = current.findIndex((child, at) => {
    const other = target[at];
    if (other === undefined || child.type !== other.type) return true;
    return (
      child.type === "other" &&
      other.type === "other" &&
      child.nodeType !== other.nodeType
    );
  });
  const at = index === -1 ? current.length : index;
  return `section boundary topology differs: ${String(current.length)} topology entries against ${String(target.length)}, first differing at entry ${String(at)} (${describeChild(current[at])} against ${describeChild(target[at])})`;
};

const boundaryChildrenOf = (document: PMNode): BoundaryChild[] | null => {
  const children: BoundaryChild[] = [];
  let hasChangeHistory = false;
  document.forEach((node, position) => {
    if (node.type.name !== "paragraph") {
      // An opaque block and a block-level range boundary (bookmark, comment
      // or move range) have no paragraph mark, so none can carry a section
      // endpoint, and no revision moves a range boundary. Their preservation
      // is verified independently; they do not belong in this topology.
      if (NOT_SECTION_TOPOLOGY.has(node.type.name)) return;
      children.push({ type: "other", nodeType: node.type.name });
      return;
    }
    const attrs = expectParagraphAttrs(node);
    const sectionProperties = attrs._sectionProperties;
    if (sectionProperties?.propertyChanges !== undefined) {
      hasChangeHistory = true;
      return;
    }
    children.push({
      type: "paragraph",
      paragraph: {
        position,
        paraId: attrs.paraId ?? undefined,
        text: node.textContent,
        sectionProperties,
      },
    });
  });
  return hasChangeHistory ? null : children;
};

/**
 * Compare section properties attached to retained top-level paragraph endpoints.
 * A section endpoint cannot be added to or removed from a retained paragraph
 * with `sectPrChange`: its previous payload is still a section endpoint.
 */
export const compareSectionBoundaryProperties = ({
  current,
  target,
  mapTargetProperties,
}: {
  current: PMNode;
  target: PMNode;
  mapTargetProperties?: (
    properties: SectionProperties,
  ) => SectionProperties | null;
}): SectionBoundaryPropertiesComparison => {
  const currentChildren = boundaryChildrenOf(current);
  const targetChildren = boundaryChildrenOf(target);
  if (!currentChildren || !targetChildren) {
    return {
      status: "unalignable",
      detail: "section boundary revision history is unsupported",
    };
  }
  if (currentChildren.length !== targetChildren.length) {
    return {
      status: "unalignable",
      detail: topologyDifference(currentChildren, targetChildren),
    };
  }

  const changes: SectionBoundaryPropertyChange[] = [];
  for (const [index, currentChild] of currentChildren.entries()) {
    const targetChild = targetChildren[index];
    if (!targetChild || currentChild.type !== targetChild.type) {
      return {
        status: "unalignable",
        detail: topologyDifference(currentChildren, targetChildren),
      };
    }
    if (currentChild.type === "other" && targetChild.type === "other") {
      if (currentChild.nodeType !== targetChild.nodeType) {
        return {
          status: "unalignable",
          detail: topologyDifference(currentChildren, targetChildren),
        };
      }
      continue;
    }
    if (currentChild.type !== "paragraph" || targetChild.type !== "paragraph") {
      return {
        status: "unalignable",
        detail: topologyDifference(currentChildren, targetChildren),
      };
    }
    const currentParagraph = currentChild.paragraph;
    const targetParagraph = targetChild.paragraph;
    if (currentParagraph.text !== targetParagraph.text) {
      return {
        status: "unalignable",
        detail: `retained paragraph text differs at topology entry ${String(index)} (${String(currentParagraph.text.length)} characters against ${String(targetParagraph.text.length)})`,
      };
    }
    const currentProperties = currentParagraph.sectionProperties;
    const targetProperties = targetParagraph.sectionProperties;
    if (currentProperties === undefined || targetProperties === undefined) {
      if (currentProperties !== targetProperties) {
        return {
          status: "unalignable",
          detail: `section endpoint presence differs at topology entry ${String(index)} (${currentProperties === undefined ? "no section break" : "a section break"} against ${targetProperties === undefined ? "no section break" : "a section break"})`,
        };
      }
      continue;
    }
    const currentWithoutHistory = withoutChangeHistory(currentProperties);
    const mappedTarget = mapTargetProperties
      ? mapTargetProperties(targetProperties)
      : targetProperties;
    if (mappedTarget === null)
      return {
        status: "unalignable",
        detail: "section references cannot be mapped",
      };
    const targetWithoutHistory = withoutChangeHistory(mappedTarget);
    if (
      canonicalJson(currentWithoutHistory) ===
      canonicalJson(targetWithoutHistory)
    )
      continue;
    changes.push({
      position: currentParagraph.position,
      current: currentWithoutHistory,
      target: targetWithoutHistory,
    });
  }
  return { status: "matched", changes };
};

const boundaryParagraphEntriesOf = (
  document: PMNode,
): BoundaryParagraph[] | null => {
  const children = boundaryChildrenOf(document);
  if (!children) return null;
  return children.flatMap((child) =>
    child.type === "paragraph" ? [child.paragraph] : [],
  );
};

const hasSectionEndpoint = (document: PMNode): boolean => {
  let found = false;
  document.forEach((node) => {
    if (
      node.type.name === "paragraph" &&
      expectParagraphAttrs(node)._sectionProperties !== undefined
    ) {
      found = true;
    }
  });
  return found;
};

type MappedSectionBoundaryProperties =
  | { kind: "inserted"; target: SectionProperties }
  | {
      kind: "retained";
      previous: SectionProperties;
      target: SectionProperties;
    };

type MapTargetProperties = (args: {
  kind: "inserted" | "retained";
  current: SectionProperties | undefined;
  target: SectionProperties;
}) => MappedSectionBoundaryProperties | null;

/**
 * Where an accepted boundary paragraph stands in the document being staged:
 * its key there, its section properties and its paragraph mark, or why it
 * has no such place.
 */
type BoundarySource<Key> =
  | {
      status: "found";
      key: Key;
      sectionProperties: SectionProperties | undefined;
      pPrMark: ParagraphMarkChange | undefined;
    }
  | { status: "missing"; detail: string };

/** One section endpoint to stage, in document order. */
type BoundaryUpdate<Key> = {
  key: Key;
  target: SectionProperties;
  previous?: SectionProperties;
};

type BoundaryPlan<Key> =
  | { status: "matched"; updates: readonly BoundaryUpdate<Key>[] }
  | { status: "unalignable"; detail: string }
  | { status: "budget-exceeded" };

/**
 * The section endpoints a target needs, planned on the accepted projection
 * of the document being staged: each accepted boundary paragraph is found
 * where it stands through `sourceOf`.
 */
const planSectionBoundaryUpdates = <Key>({
  accepted,
  target,
  originalRevisionIdSeed,
  maxRanges,
  mapTargetProperties,
  sourceOf,
}: {
  accepted: PMNode;
  target: PMNode;
  originalRevisionIdSeed: number;
  maxRanges: number;
  mapTargetProperties: MapTargetProperties;
  sourceOf: (paragraph: BoundaryParagraph) => BoundarySource<Key>;
}): BoundaryPlan<Key> => {
  const reviewed = boundaryParagraphEntriesOf(accepted);
  const targets = boundaryParagraphEntriesOf(target);
  if (!reviewed || !targets) {
    return {
      status: "unalignable",
      detail: "section boundary revision history is unsupported",
    };
  }
  if (reviewed.length !== targets.length) {
    return {
      status: "unalignable",
      detail: `retained paragraph count differs (${String(reviewed.length)} against ${String(targets.length)})`,
    };
  }
  const updates: BoundaryUpdate<Key>[] = [];
  for (const [index, reviewedParagraph] of reviewed.entries()) {
    const targetParagraph = targets[index];
    if (!targetParagraph || reviewedParagraph.text !== targetParagraph.text) {
      return {
        status: "unalignable",
        detail: `retained paragraph text differs at ${index}`,
      };
    }
    if (targetParagraph.sectionProperties === undefined) {
      if (reviewedParagraph.sectionProperties !== undefined) {
        return {
          status: "unalignable",
          detail: `section endpoint presence differs at paragraph ${String(index)} (a section break against no section break)`,
        };
      }
      continue;
    }
    const targetProperties = withoutChangeHistory(
      targetParagraph.sectionProperties,
    );
    if (
      reviewedParagraph.sectionProperties !== undefined &&
      canonicalJson(
        withoutChangeHistory(reviewedParagraph.sectionProperties),
      ) === canonicalJson(targetProperties)
    ) {
      continue;
    }
    const source = sourceOf(reviewedParagraph);
    if (source.status === "missing")
      return { status: "unalignable", detail: source.detail };
    const currentProperties = source.sectionProperties;
    const marker = source.pPrMark;
    // A paragraph moved here carries a new mark as an inserted one does.
    if (
      (marker?.kind === "ins" || marker?.kind === "moveTo") &&
      marker.info.id >= originalRevisionIdSeed
    ) {
      if (currentProperties !== undefined) {
        return {
          status: "unalignable",
          detail: "inserted endpoint already has section properties",
        };
      }
      const staged = mapTargetProperties({
        kind: "inserted",
        current: undefined,
        target: targetProperties,
      });
      if (!staged || staged.kind !== "inserted") {
        return {
          status: "unalignable",
          detail: "inserted section references cannot be mapped",
        };
      }
      updates.push({ key: source.key, target: staged.target });
      continue;
    }
    if (
      currentProperties === undefined ||
      currentProperties.propertyChanges !== undefined
    ) {
      return {
        status: "unalignable",
        detail: "retained endpoint cannot carry a section change",
      };
    }
    const staged = mapTargetProperties({
      kind: "retained",
      current: withoutChangeHistory(currentProperties),
      target: targetProperties,
    });
    if (!staged || staged.kind !== "retained") {
      return {
        status: "unalignable",
        detail: "retained section references cannot be mapped",
      };
    }
    updates.push({
      key: source.key,
      previous: staged.previous,
      target: staged.target,
    });
  }
  if (updates.length > maxRanges) return { status: "budget-exceeded" };
  return { status: "matched", updates };
};

/**
 * An endpoint's section properties with the tracked change that stages
 * `update` on it, under revision `id`.
 */
type StagedBoundaryPropertiesOptions = {
  update: BoundaryUpdate<unknown>;
  id: number;
  author: string;
  date: string;
};

const stagedBoundaryProperties = ({
  update,
  id,
  author,
  date,
}: StagedBoundaryPropertiesOptions): SectionProperties => {
  const previousReferences =
    update.previous === undefined
      ? {}
      : sectionReferenceHistory({
          previous: update.previous,
          target: update.target,
        });
  return {
    ...update.target,
    propertyChanges: [
      {
        type: "sectionPropertyChange" as const,
        info: { id, author, date },
        ...(update.previous === undefined
          ? {}
          : { previousProperties: update.previous }),
        ...(previousReferences !== undefined && { previousReferences }),
        currentProperties: update.target,
      },
    ],
  };
};

type StageSectionBoundaryOperationsResult =
  | {
      status: "matched";
      operations: readonly SetSectionEndpointOp[];
      nextRevisionId: number;
    }
  | { status: "unalignable"; detail: string }
  | { status: "budget-exceeded" };

/**
 * Plan section deltas on the accepted projection of `document` and find each
 * boundary in the authored document by paragraph id. Emit one operation per
 * endpoint, assigning revision ids from the last endpoint back.
 */
export const stageSectionBoundaryOperations = ({
  document,
  accepted,
  target,
  originalRevisionIdSeed,
  revisionStamp,
  author,
  maxRanges,
  mapTargetProperties,
}: {
  document: Document;
  accepted: () => PMNode;
  target: PMNode;
  originalRevisionIdSeed: number;
  revisionStamp: { idSeed: number; date: string };
  author: string;
  maxRanges: number;
  mapTargetProperties: MapTargetProperties;
}): StageSectionBoundaryOperationsResult => {
  if (!Number.isSafeInteger(maxRanges) || maxRanges < 0)
    return { status: "budget-exceeded" };
  if (!hasSectionEndpoint(target))
    return {
      status: "matched",
      operations: [],
      nextRevisionId: revisionStamp.idSeed,
    };
  // Section endpoints are top-level paragraphs of the body.
  const paragraphs = new Map<string, Paragraph[]>();
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph" || block.paraId === undefined) continue;
    const key = block.paraId.toUpperCase();
    const existing = paragraphs.get(key);
    if (existing) existing.push(block);
    else paragraphs.set(key, [block]);
  }
  const plan = planSectionBoundaryUpdates({
    accepted: accepted(),
    target,
    originalRevisionIdSeed,
    maxRanges,
    mapTargetProperties,
    sourceOf: (paragraph) => {
      const found =
        paragraph.paraId === undefined
          ? []
          : (paragraphs.get(paragraph.paraId.toUpperCase()) ?? []);
      const [current] = found;
      if (current === undefined || current.paraId === undefined)
        return { status: "missing", detail: "boundary has no source position" };
      if (found.length > 1)
        return {
          status: "missing",
          detail: "boundary paragraph id is ambiguous",
        };
      return {
        status: "found",
        key: { paraId: current.paraId, order: paragraph.position },
        sectionProperties: current.sectionProperties,
        pPrMark: current.pPrMark,
      };
    },
  });
  if (plan.status !== "matched") return plan;
  let nextRevisionId = revisionStamp.idSeed;
  const operations = plan.updates
    .toSorted((left, right) => right.key.order - left.key.order)
    .map((update): SetSectionEndpointOp => ({
      type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
      endpoint: { type: "paragraph", blockId: update.key.paraId },
      properties: {
        type: "present",
        value: stagedBoundaryProperties({
          update,
          id: nextRevisionId++,
          author,
          date: revisionStamp.date,
        }),
      },
    }));
  return { status: "matched", operations, nextRevisionId };
};
