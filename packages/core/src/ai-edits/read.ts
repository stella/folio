/**
 * Pure document-reading helpers over a ProseMirror `doc`. These walk a
 * `PMNode` with no `EditorView`, no DOM, and no reviewer instance, so the
 * headless {@link FolioDocxReviewer} and a live React/Vue editor can read the
 * same tracked changes and comment anchors from whichever `doc` they hold.
 *
 * Block ids are resolved through {@link createFolioAIEditSnapshot} so a change
 * or anchor reports the same stable `w14:paraId` / `seq-NNNN` block id the
 * snapshot and apply layers use.
 */

import { panic } from "better-result";
import type { Node as PMNode } from "prosemirror-model";

import { OP_STORIES, type OpStory } from "@stll/docx-core/ops";

import {
  expectParagraphAttrs,
  expectPreservedXmlAttrs,
  expectRunPropertyChangeMarkAttrs,
  expectTrackedChangeMarkAttrs,
} from "../prosemirror/attrs";
import {
  type FolioNodeRevisionKind,
  getFolioNodeRevisionCarriers,
  propertyRevisionMetadata,
} from "../prosemirror/revisionCarriers";
import {
  expandRunFormattingCarrier,
  runFormattingCarrierReviewText,
  runFormattingInlineAtomCleanText,
  runFormattingInlineAtomDisposition,
  runFormattingInlineAtomResultText,
  structuredFieldText,
} from "../prosemirror/runFormattingInlineCarriers";
import { getTableCellMergeChange } from "../prosemirror/tableCellMergeRevision";
import { isTableRowRevisionCompanion } from "../prosemirror/tableRowRevisionOwnership";
import {
  enclosingInsertionAncestors,
  trackedRevisionLayerOf,
} from "../prosemirror/trackedRevisionPath";
import type { RunPropertyChange } from "../types/document";
import { commentAnchorIdsForNode } from "./comment-lifecycle";
import { readerTextOf } from "./note-references";
import {
  collectNoteReferenceLabels,
  createFolioAIEditSnapshot,
  sourceDocumentOf,
} from "./snapshot";
import type { FolioAIEditSnapshot } from "./types";

export type FolioReviewChangeKind =
  | "insertion"
  | "deletion"
  | "formatting"
  | "rowInserted"
  | "rowDeleted"
  | "cellInserted"
  | "cellDeleted"
  | "cellMerged"
  | FolioNodeRevisionKind;

/**
 * Runtime census of every tracked-change discriminator the reviewer exposes.
 *
 * The total Record is intentional: adding a new FolioReviewChangeKind without
 * adding it here is a compile-time error. Cross-product persistence tests use
 * this census, so a newly modeled revision cannot silently miss the resolver
 * and serialization matrix.
 */
export const FOLIO_REVIEW_CHANGE_KINDS: Readonly<{
  readonly insertion: "insertion";
  readonly deletion: "deletion";
  readonly formatting: "formatting";
  readonly rowInserted: "rowInserted";
  readonly rowDeleted: "rowDeleted";
  readonly cellInserted: "cellInserted";
  readonly cellDeleted: "cellDeleted";
  readonly cellMerged: "cellMerged";
  readonly paragraphMarkInserted: "paragraphMarkInserted";
  readonly paragraphMarkDeleted: "paragraphMarkDeleted";
  readonly paragraphPropertiesChanged: "paragraphPropertiesChanged";
  readonly sectionPropertiesChanged: "sectionPropertiesChanged";
  readonly tablePropertiesChanged: "tablePropertiesChanged";
  readonly tablePropertyExceptionsChanged: "tablePropertyExceptionsChanged";
  readonly rowPropertiesChanged: "rowPropertiesChanged";
  readonly cellPropertiesChanged: "cellPropertiesChanged";
}> = Object.freeze({
  insertion: "insertion",
  deletion: "deletion",
  formatting: "formatting",
  rowInserted: "rowInserted",
  rowDeleted: "rowDeleted",
  cellInserted: "cellInserted",
  cellDeleted: "cellDeleted",
  cellMerged: "cellMerged",
  paragraphMarkInserted: "paragraphMarkInserted",
  paragraphMarkDeleted: "paragraphMarkDeleted",
  paragraphPropertiesChanged: "paragraphPropertiesChanged",
  sectionPropertiesChanged: "sectionPropertiesChanged",
  tablePropertiesChanged: "tablePropertiesChanged",
  tablePropertyExceptionsChanged: "tablePropertyExceptionsChanged",
  rowPropertiesChanged: "rowPropertiesChanged",
  cellPropertiesChanged: "cellPropertiesChanged",
} as const satisfies Record<FolioReviewChangeKind, FolioReviewChangeKind>);

/** A story of the document, named as a reader or an edit addresses it. */
export type FolioDocumentStoryHandle =
  | { type: "main" }
  | { type: "header"; relationshipId: string }
  | { type: "footer"; relationshipId: string }
  | { type: "footnote"; noteId: number }
  | { type: "endnote"; noteId: number };

/** A numbering definition: an abstract one, or a numbering instance over it. */
export type FolioNumberingDefinition =
  | { type: "abstract"; abstractNumId: number }
  | { type: "instance"; numId: number };

/**
 * The part of the document a tracked change stands in. A record in a part no
 * other kind names, such as a glossary document, is listed by its path.
 */
export type FolioReviewPart =
  | { type: "story"; story: FolioDocumentStoryHandle }
  | { type: "comment"; commentId: number }
  | { type: "numbering"; definition: FolioNumberingDefinition }
  | { type: "styles" }
  | { type: "package"; path: string };

/** The document body as a {@link FolioReviewPart}. */
export const FOLIO_BODY_PART: FolioReviewPart = Object.freeze({
  type: "story",
  story: Object.freeze({ type: "main" }),
});

/** The session's name for a story. */
export const canonicalOpStory = (story: FolioDocumentStoryHandle): OpStory => {
  switch (story.type) {
    case "main":
      return OP_STORIES.MAIN;
    case "header":
    case "footer":
      return { kind: story.type, rId: story.relationshipId };
    case "footnote":
    case "endnote":
      return { kind: story.type, id: story.noteId };
    default: {
      const unreachable: never = story;
      return panic("Unknown reviewer story", { story: unreachable });
    }
  }
};

/** A part as a message names it, such as `the header rId7`. */
export const describeReviewPart = (part: FolioReviewPart): string => {
  switch (part.type) {
    case "styles":
      return "the styles";
    case "comment":
      return `comment ${String(part.commentId)}`;
    case "numbering": {
      const { definition } = part;
      switch (definition.type) {
        case "abstract":
          return `the abstract numbering ${String(definition.abstractNumId)}`;
        case "instance":
          return `the numbering ${String(definition.numId)}`;
        default:
          definition satisfies never;
          return panic("Unknown review part", { part });
      }
    }
    case "package":
      return `the part ${part.path}`;
    case "story": {
      const { story } = part;
      switch (story.type) {
        case "main":
          return "the body";
        case "header":
        case "footer":
          return `the ${story.type} ${story.relationshipId}`;
        case "footnote":
        case "endnote":
          return `${story.type} ${String(story.noteId)}`;
        default:
          story satisfies never;
          return panic("Unknown review part", { part });
      }
    }
    default:
      part satisfies never;
      return panic("Unknown review part", { part });
  }
};

/** Whether `left` and `right` name the same part. */
export const sameReviewPart = (
  left: FolioReviewPart,
  right: FolioReviewPart,
): boolean => describeReviewPart(left) === describeReviewPart(right);

type ReviewChangeRecord = {
  /**
   * The tracked-change revision id — the OOXML `w:id` carried on the
   * revision marker. A text replacement produces two changes (a deletion side
   * and an insertion side) with distinct ids.
   */
  id: number;
  author: string;
  /** ISO date the change was authored, or `null` when the source omitted it. */
  date: string | null;
  /** Affected text, including row or cell content for structural revisions. */
  text: string;
  /**
   * Stable id of the containing body block (Word `w14:paraId` or `seq-NNNN`).
   * `null` when the change sits in a block with no surviving visible text,
   * which has no snapshot block.
   */
  blockId: string | null;
  part: FolioReviewPart;
};

/**
 * A tracked change the document states and folio keeps, but cannot accept or
 * reject: a save writes it back as it was.
 */
export type FolioUnsupportedReviewChange = ReviewChangeRecord & {
  type: "unsupported";
  /** The element that records it, such as `w:numberingChange`. */
  element: string;
};

/** A tracked change of the document. */
export type FolioReviewChange =
  | (ReviewChangeRecord & { type: FolioReviewChangeKind })
  | FolioUnsupportedReviewChange;

/** A change read from a projection, before the part it stands in is named. */
type ProjectedReviewChange = Omit<ReviewChangeRecord, "part"> & {
  type: FolioReviewChangeKind;
};

/** A tracked change an accept-all or reject-all left pending, and why. */
export type FolioReviewResolutionSkip = {
  /** The change's revision id, as {@link FolioReviewChange.id}. */
  id: number;
  /** The part of the document it stands in. */
  part: FolioReviewPart;
  message: string;
} & (
  | {
      /**
       * Resolving it would change the content of a content control whose
       * `w:lock` is `contentLocked` or `sdtContentLocked`, or remove one whose
       * lock is `sdtLocked` or `sdtContentLocked`.
       */
      reason: "contentControlLock";
    }
  | {
      /** See {@link FolioUnsupportedReviewChange}. */
      reason: "unsupported";
      element: string;
    }
);

/** What an accept-all or reject-all did. */
export type FolioReviewResolution = {
  /** The ordinary tracked changes it resolved. */
  resolved: number;
  /** The changes it left pending, each as it was. */
  skipped: FolioReviewResolutionSkip[];
  /**
   * Paragraphs the resolution joined into another (a resolved paragraph mark
   * leaves the paragraph after it), each with the paragraph that holds its
   * content now. A host holding a removed id re-anchors on its survivor.
   * Reported by a canonical reviewer; absent when nothing joined.
   */
  absorbedBlocks?: readonly FolioAbsorbedBlock[];
};

/** A paragraph an edit joined into another, and the paragraph it joined. */
export type FolioAbsorbedBlock = {
  /** The removed paragraph's id; it names no block any more. */
  blockId: string;
  /** The paragraph that holds its content now. */
  survivorBlockId: string;
};

/** A comment anchor (the ranged text a comment marks) discovered in the body. */
export type FolioCommentAnchor = {
  commentId: number;
  /** Stable id of the anchored body block, or `null` when the anchor is absent. */
  blockId: string | null;
  /** The document text the comment is anchored to. */
  quote: string;
};

/** Map each snapshot block's start position to its stable id. */
const blockStartIdsFromDoc = (doc: PMNode): Map<number, string> => {
  return blockStartIdsFromSnapshot(createFolioAIEditSnapshot(doc));
};

/** Map an existing snapshot's block starts without projecting its document again. */
const blockStartIdsFromSnapshot = (
  snapshot: FolioAIEditSnapshot,
): Map<number, string> => {
  const starts = new Map<number, string>();
  for (const anchor of Object.values(snapshot.anchors)) {
    starts.set(anchor.from, anchor.id);
  }
  return starts;
};

type FirstBlockIdWithinParams = {
  node: PMNode;
  nodePos: number;
  blockStarts: ReadonlyMap<number, string> | null;
};

const firstBlockIdWithin = ({
  node,
  nodePos,
  blockStarts,
}: FirstBlockIdWithinParams): string | null => {
  if (!blockStarts) {
    return null;
  }
  let blockId: string | null = null;
  node.descendants((child, relativePos) => {
    if (blockId !== null || !child.isTextblock) {
      return blockId === null;
    }
    blockId = blockStarts.get(nodePos + 1 + relativePos) ?? null;
    return false;
  });
  return blockId;
};

/** An enclosing table row whose structural revision also marked its runs. */
type RowRevisionScope = {
  /** Document position one past the row, where the scope ends. */
  end: number;
  /** The run revision the row's marker wrote (`insertion` for `w:trPr/w:ins`). */
  kind: "insertion" | "deletion";
  /** The row's own change, which the folded run marks belong to. */
  change: ProjectedReviewChange;
  /** The row change's key among the grouped changes. */
  key: string;
};

type InlineBoundary = {
  hyperlink: string | null;
  /**
   * Every comment the run sits in, in id order: comments nest, and a
   * comment that starts or ends inside another is a boundary too.
   */
  comments: string;
  revisionParents: string;
};

type InlineChangeRange = {
  start: number;
  end: number;
  firstBoundary: InlineBoundary;
  lastBoundary: InlineBoundary;
};

type TrackedChangeGroup = { change: FolioReviewChange; ids: number[] };

/**
 * The paragraph-mark revision a marked row writes on its cells' paragraphs:
 * a row deletion deletes each cell paragraph's mark with it, an insertion
 * inserts it. The row's entry stands for those marks as it does for its runs.
 */
const ROW_PARAGRAPH_MARK_CARRIERS = {
  insertion: "paragraphMarkInserted",
  deletion: "paragraphMarkDeleted",
} as const satisfies Record<RowRevisionScope["kind"], FolioNodeRevisionKind>;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null;

/** The fields of a custom XML block that record a change of its own tags. */
const CUSTOM_XML_TAG_RECORDS: ReadonlySet<string> = new Set([
  "insertion",
  "deletion",
]);

type RecordIdSink = {
  revision: (id: number) => void;
  /** A custom XML block's tags record their change under an annotation id. */
  changeRange: (id: number) => void;
};

const visitRecordIds = (value: unknown, sink: RecordIdSink): void => {
  if (Array.isArray(value)) {
    for (const item of value) visitRecordIds(item, sink);
    return;
  }
  if (value instanceof Map) {
    for (const item of value.values()) visitRecordIds(item, sink);
    return;
  }
  if (!isRecord(value)) return;
  const customXml = value["type"] === "blockCustomXml";
  for (const [key, field] of Object.entries(value)) {
    if (key === "sourceXml" || key === "gridSourceXml") continue;
    if (customXml && CUSTOM_XML_TAG_RECORDS.has(key)) {
      const info = isRecord(field) ? field["info"] : undefined;
      if (isRecord(info) && typeof info["id"] === "number")
        sink.changeRange(info["id"]);
      continue;
    }
    if (
      (key === "info" || key === "gridChange") &&
      isRecord(field) &&
      typeof field["id"] === "number"
    )
      sink.revision(field["id"]);
    visitRecordIds(field, sink);
  }
};

/**
 * Every change id a model value holds: each tracked record carries its
 * `info`, and a table grid revision its own `id`.
 */
export const revisionIdsIn = (value: unknown, ids = new Set<number>()) => {
  const add = (id: number) => {
    ids.add(id);
  };
  visitRecordIds(value, { revision: add, changeRange: add });
  return ids;
};

/** The ids a model value's changes hold, each in its own id space. */
export type ModelChangeIds = {
  revisionIds: Set<number>;
  /** The custom XML range starts that record a change. */
  changeRangeIds: Set<number>;
};

/** {@link revisionIdsIn} with a custom XML range's annotation ids apart. */
export const changeIdsBySpaceIn = (value: unknown): ModelChangeIds => {
  const ids: ModelChangeIds = {
    revisionIds: new Set(),
    changeRangeIds: new Set(),
  };
  visitRecordIds(value, {
    revision: (id) => {
      ids.revisionIds.add(id);
    },
    changeRange: (id) => {
      ids.changeRangeIds.add(id);
    },
  });
  return ids;
};

/** The grid revision a table node keeps with its source formatting, if any. */
const tableGridRevisionId = (node: PMNode): number | null => {
  const formatting: unknown = node.attrs["_originalFormatting"];
  if (!isRecord(formatting)) return null;
  const gridChange = formatting["gridChange"];
  return isRecord(gridChange) && typeof gridChange["id"] === "number"
    ? gridChange["id"]
    : null;
};

type CollectNestedTableRevisionsOptions = {
  node: PMNode;
  copies: Map<number, number>;
  originals: Set<number>;
  groupId: number | null;
};
const collectNestedTableRevisionCopies = ({
  node,
  copies,
  originals,
  groupId,
}: CollectNestedTableRevisionsOptions): void => {
  const formatting: unknown = node.attrs["_originalFormatting"];
  if (!isRecord(formatting)) return;
  const grid = formatting["gridChange"];
  if (!isRecord(grid)) return;
  const geometry = grid["geometryChange"];
  if (!isRecord(geometry) || geometry["type"] !== "mergeCells") return;
  const moves = geometry["nestedMoves"];
  if (!Array.isArray(moves)) return;
  const anchors = new Set<number>();
  for (const move of moves) {
    if (!isRecord(move)) continue;
    const omitted = move["omittedTable"];
    if (groupId !== null && Array.isArray(omitted) && omitted.length === 2)
      for (const id of omitted)
        if (typeof id === "number" && id !== groupId) anchors.add(id);
    if (!Array.isArray(move["revisions"])) continue;
    for (const pair of move["revisions"]) {
      if (!Array.isArray(pair) || pair.length !== 2) continue;
      const [source, temporary] = pair;
      if (
        typeof source === "number" &&
        typeof temporary === "number" &&
        source !== temporary
      ) {
        copies.set(temporary, source);
        originals.add(source);
      }
    }
  }
  if (groupId === null || anchors.size === 0) return;
  node.descendants((child, pos) => {
    if (child.type.name !== "table") return;
    for (const { id, type } of getFolioNodeRevisionCarriers(child, pos)) {
      if (type === "tablePropertiesChanged" && anchors.has(id))
        copies.set(id, groupId);
    }
  });
};

const rowRevisionMarkers = [
  ["trIns", "rowInserted"],
  ["trDel", "rowDeleted"],
] as const;

/**
 * Revision ids from collapsed continuation cells that a tracked row owns.
 * A continuation cell with its own merge revision is listed separately.
 */
const continuationRevisionIdsByRow = (
  table: PMNode,
  tablePos: number,
): Map<number, Set<number>> => {
  const rowPositions: (number | undefined)[] = [];
  table.forEach((row, offset) => {
    const tracked = rowRevisionMarkers.some(([attribute]) => {
      const marker: unknown = row.attrs[attribute];
      return isRecord(marker) && typeof marker["revisionId"] === "number";
    });
    rowPositions.push(tracked ? tablePos + 1 + offset : undefined);
  });
  const byRow = new Map<number, Set<number>>();
  table.forEach((row, _offset, rowIndex) => {
    row.forEach((cell) => {
      const continuations: unknown = cell.attrs["_docxVMergeContinuationCells"];
      if (!Array.isArray(continuations)) return;
      continuations.forEach((continuation: unknown, index) => {
        if (getTableCellMergeChange(continuation)) return;
        const rowPos = rowPositions[rowIndex + 1 + index];
        if (rowPos === undefined) return;
        const ids = byRow.get(rowPos) ?? new Set<number>();
        revisionIdsIn(continuation, ids);
        if (ids.size > 0) byRow.set(rowPos, ids);
      });
    });
  });
  return byRow;
};

/** Shared revision interpreter; a null block map omits unrelated block-id projection. */
export type OwnedRevisionRange = {
  author: string;
  type: FolioReviewChangeKind;
  from: number;
  to: number;
};

const getTrackedChangeGroupsFromProjectedDoc = (
  doc: PMNode,
  blockStarts: ReadonlyMap<number, string> | null,
  revisionRanges?: OwnedRevisionRange[],
): TrackedChangeGroup[] => {
  const insertionType = doc.type.schema.marks["insertion"];
  const deletionType = doc.type.schema.marks["deletion"];
  const grouped = new Map<string, ProjectedReviewChange>();
  const inlineRanges = new Map<string, InlineChangeRange>();
  const lastInlineGroupByPath = new Map<string, string>();
  const transparentInlineEnds = new Map<number, number>();
  const transparentGap = (start: number, end: number): boolean => {
    let pos = start;
    while (pos < end) {
      const next = transparentInlineEnds.get(pos);
      if (next === undefined) return false;
      pos = next;
    }
    return pos === end;
  };
  const structuralChangeCellPositions = new Map<string, Set<number>>();
  // Innermost enclosing marked row first: a table nested in a marked row can
  // carry a marked row of its own.
  const rowRevisionScopes: RowRevisionScope[] = [];
  const deletedFieldScopes: {
    end: number;
    layers: readonly {
      kind: "insertion" | "deletion";
      revision: { id: number };
    }[];
  }[] = [];
  // Revision ids an entry stands for beyond its own: the run marks a row
  // folds, the content of continuation cells, a table's grid revision.
  // Resolving the entry reaches them.
  const foldedIds = new Map<string, Set<number>>();
  const nestedTableRevisionCopies = new Map<number, number>();
  const nestedTableRevisionOriginals = new Set<number>();
  const fold = (key: string, ids: Iterable<number>) => {
    const folded = foldedIds.get(key) ?? new Set<number>();
    for (const id of ids) folded.add(id);
    foldedIds.set(key, folded);
  };
  const continuationRevisions = new Map<number, Set<number>>();
  const continuationRevisionsOwnedByRows = new Set<number>();
  const derivedFormattingRepresentationPositions = new Set<number>();
  const noteReferences = collectNoteReferenceLabels(doc);
  let currentBlockId: string | null = null;

  const listFormatting = (
    changes: Iterable<RunPropertyChange>,
    text: string,
    from: number,
    to: number,
  ) => {
    for (const change of changes) {
      revisionRanges?.push({
        type: "formatting",
        author: change.info.author,
        from,
        to,
      });
      const key = `${currentBlockId ?? ""}:formatting:${String(change.info.id)}`;
      const existing = grouped.get(key);
      if (existing) {
        existing.text += text;
        continue;
      }
      grouped.set(key, {
        id: change.info.id,
        type: "formatting",
        author: change.info.author,
        date: change.info.date ?? null,
        text,
        blockId: currentBlockId,
      });
    }
  };

  doc.descendants((node, pos) => {
    if (node.type.name === "commentReference") {
      transparentInlineEnds.set(pos, pos + node.nodeSize);
    }
    while (pos >= (rowRevisionScopes.at(-1)?.end ?? Number.POSITIVE_INFINITY)) {
      rowRevisionScopes.pop();
    }
    while (
      pos >= (deletedFieldScopes.at(-1)?.end ?? Number.POSITIVE_INFINITY)
    ) {
      deletedFieldScopes.pop();
    }
    const nodeRevisionCarriers = getFolioNodeRevisionCarriers(node, pos);
    if (nodeRevisionCarriers.length > 0) {
      const blockId = node.isTextblock
        ? (blockStarts?.get(pos) ?? null)
        : firstBlockIdWithin({ node, nodePos: pos, blockStarts });
      nodeRevisionCarriers.forEach((carrier, carrierIndex) => {
        revisionRanges?.push({
          type: carrier.type,
          author: carrier.author,
          from: carrier.from,
          to: carrier.to,
        });
        const rowScope = rowRevisionScopes.at(-1);
        if (
          rowScope !== undefined &&
          ROW_PARAGRAPH_MARK_CARRIERS[rowScope.kind] === carrier.type &&
          !nestedTableRevisionCopies.has(carrier.id) &&
          !nestedTableRevisionOriginals.has(carrier.id) &&
          isTableRowRevisionCompanion({
            row: rowScope.change,
            candidate: carrier,
          })
        ) {
          fold(rowScope.key, [carrier.id, ...(carrier.alsoIds ?? [])]);
          return;
        }
        // The boxes one tracked run held are lifted out as standalone boxes
        // that each carry the run's revision: they list as that one change.
        const key =
          node.type.name === "textBox"
            ? `textBox:${carrier.type}:${String(carrier.id)}`
            : `node:${String(pos)}:${carrier.type}:${String(carrier.id)}:${String(carrierIndex)}`;
        if (carrier.alsoIds !== undefined) fold(key, carrier.alsoIds);
        const existing = grouped.get(key);
        if (existing) {
          existing.text += carrier.text;
          return;
        }
        grouped.set(key, {
          id: carrier.id,
          type: carrier.type,
          author: carrier.author,
          date: carrier.date,
          text: carrier.text,
          blockId,
        });
      });
    }
    if (node.type.name === "table") {
      const gridId = tableGridRevisionId(node);
      collectNestedTableRevisionCopies({
        node,
        copies: nestedTableRevisionCopies,
        originals: nestedTableRevisionOriginals,
        groupId:
          nodeRevisionCarriers.find(
            ({ type }) => type === "tablePropertiesChanged",
          )?.id ?? gridId,
      });
      for (const [rowPos, ids] of continuationRevisionIdsByRow(node, pos)) {
        continuationRevisions.set(rowPos, ids);
        for (const id of ids) continuationRevisionsOwnedByRows.add(id);
      }
      if (gridId !== null) {
        // A grid revision has no author or date of its own; it is part of
        // the table's property change, or lists as one when there is none.
        const tableChangeKey = [...grouped.entries()].find(
          ([key, change]) =>
            key.startsWith(`node:${String(pos)}:`) &&
            change.type === "tablePropertiesChanged",
        )?.[0];
        if (tableChangeKey !== undefined) fold(tableChangeKey, [gridId]);
        else
          grouped.set(`grid:${String(gridId)}:${String(pos)}`, {
            id: gridId,
            type: "tablePropertiesChanged",
            author: "",
            date: null,
            text: node.textContent,
            blockId: firstBlockIdWithin({ node, nodePos: pos, blockStarts }),
          });
      }
    }
    if (node.type.name === "tableRow") {
      for (const [attrName, kind] of rowRevisionMarkers) {
        const marker = node.attrs[attrName];
        if (
          typeof marker !== "object" ||
          marker === null ||
          !("revisionId" in marker) ||
          typeof marker.revisionId !== "number"
        ) {
          continue;
        }
        const revisionId = marker.revisionId;
        const author = "author" in marker ? marker.author : undefined;
        const date = "date" in marker ? marker.date : undefined;
        const change: ProjectedReviewChange = {
          id: revisionId,
          type: kind,
          author: typeof author === "string" ? author : "",
          date: typeof date === "string" ? date : null,
          text: node.textContent,
          blockId: firstBlockIdWithin({ node, nodePos: pos, blockStarts }),
        };
        const key = `row:${kind}:${revisionId}:${String(pos)}`;
        revisionRanges?.push({
          type: kind,
          author: change.author,
          from: pos,
          to: pos + node.nodeSize,
        });
        grouped.set(key, change);
        fold(key, continuationRevisions.get(pos) ?? []);
        rowRevisionScopes.push({
          end: pos + node.nodeSize,
          kind: kind === "rowInserted" ? "insertion" : "deletion",
          change,
          key,
        });
      }
    }
    if (node.type.name === "tableCell" || node.type.name === "tableHeader") {
      const marker = node.attrs["cellMarker"];
      if (
        typeof marker === "object" &&
        marker !== null &&
        "kind" in marker &&
        (marker.kind === "ins" ||
          marker.kind === "del" ||
          marker.kind === "merge") &&
        "info" in marker &&
        typeof marker.info === "object" &&
        marker.info !== null &&
        "revisionId" in marker.info &&
        typeof marker.info.revisionId === "number"
      ) {
        const revisionId = marker.info.revisionId;
        const author = "author" in marker.info ? marker.info.author : undefined;
        const date = "date" in marker.info ? marker.info.date : undefined;
        let kind: FolioReviewChangeKind = "cellMerged";
        if (marker.kind === "ins") {
          kind = "cellInserted";
        } else if (marker.kind === "del") {
          kind = "cellDeleted";
        }
        const key = `cell:${kind}:${revisionId}`;
        const text = node.textContent;
        const blockId = firstBlockIdWithin({ node, nodePos: pos, blockStarts });
        const existing = grouped.get(key);
        const cellPositions =
          structuralChangeCellPositions.get(key) ?? new Set<number>();
        const shouldAppendText =
          existing !== undefined && !cellPositions.has(pos);
        revisionRanges?.push({
          type: kind,
          author: typeof author === "string" ? author : "",
          from: pos,
          to: pos + node.nodeSize,
        });
        grouped.set(key, {
          id: revisionId,
          type: kind,
          author: typeof author === "string" ? author : "",
          date: typeof date === "string" ? date : null,
          text:
            shouldAppendText && existing.text.length > 0 && text.length > 0
              ? `${existing.text}\n${text}`
              : existing?.text || text,
          blockId: existing?.blockId ?? blockId,
        });
        cellPositions.add(pos);
        structuralChangeCellPositions.set(key, cellPositions);
      }
      const continuationCells = node.attrs["_docxVMergeContinuationCells"];
      if (Array.isArray(continuationCells)) {
        for (const value of continuationCells) {
          const continuationCell: unknown = value;
          const change = getTableCellMergeChange(continuationCell);
          if (!change) {
            if (!isRecord(continuationCell)) continue;
            const properties = continuationCell["propertyChanges"];
            if (Array.isArray(properties)) {
              for (const property of properties) {
                if (!isRecord(property)) continue;
                const metadata = propertyRevisionMetadata(property["info"]);
                if (
                  metadata === null ||
                  continuationRevisionsOwnedByRows.has(metadata.id)
                )
                  continue;
                const type = "cellPropertiesChanged";
                revisionRanges?.push({
                  type,
                  author: metadata.author,
                  from: pos,
                  to: pos + node.nodeSize,
                });
                grouped.set(`continuation:${String(pos)}:${metadata.id}`, {
                  ...metadata,
                  type,
                  text: "",
                  blockId: firstBlockIdWithin({
                    node,
                    nodePos: pos,
                    blockStarts,
                  }),
                });
              }
            }
            const structuralChange = continuationCell["structuralChange"];
            if (!isRecord(structuralChange)) continue;
            const kind = structuralChange["type"];
            if (kind !== "tableCellInsertion" && kind !== "tableCellDeletion")
              continue;
            const info = structuralChange["info"];
            if (!isRecord(info) || typeof info["id"] !== "number") continue;
            const id = info["id"];
            if (continuationRevisionsOwnedByRows.has(id)) continue;
            const type =
              kind === "tableCellInsertion" ? "cellInserted" : "cellDeleted";
            const author =
              typeof info["author"] === "string" ? info["author"] : "";
            revisionRanges?.push({
              type,
              author,
              from: pos,
              to: pos + node.nodeSize,
            });
            const key = `cell:${type}:${id}`;
            if (grouped.has(key)) continue;
            // The collapsed cell has no visible text node or block anchor.
            grouped.set(key, {
              id,
              type,
              author,
              date: typeof info["date"] === "string" ? info["date"] : null,
              text: "",
              blockId: firstBlockIdWithin({ node, nodePos: pos, blockStarts }),
            });
            continue;
          }
          const revisionId = change.info.id;
          revisionRanges?.push({
            type: "cellMerged",
            author: change.info.author,
            from: pos,
            to: pos + node.nodeSize,
          });
          const key = `cell:cellMerged:${revisionId}`;
          const existing = grouped.get(key);
          const text = node.textContent;
          const cellPositions =
            structuralChangeCellPositions.get(key) ?? new Set<number>();
          const shouldAppendText =
            existing !== undefined && !cellPositions.has(pos);
          grouped.set(key, {
            id: revisionId,
            type: "cellMerged",
            author: change.info.author,
            date: change.info.date ?? null,
            text:
              shouldAppendText && existing.text.length > 0 && text.length > 0
                ? `${existing.text}\n${text}`
                : existing?.text || text,
            blockId:
              existing?.blockId ??
              firstBlockIdWithin({ node, nodePos: pos, blockStarts }),
          });
          cellPositions.add(pos);
          structuralChangeCellPositions.set(key, cellPositions);
          // The continuation cell has no node of its own: what else it
          // holds belongs to the merge that folded it.
          fold(key, revisionIdsIn(continuationCell));
        }
      }
    }
    if (node.isTextblock) {
      currentBlockId = blockStarts?.get(pos) ?? null;
      return true;
    }
    if (!node.isInline) {
      return undefined;
    }
    if (!derivedFormattingRepresentationPositions.has(pos)) {
      const disposition = runFormattingInlineAtomDisposition(node);
      const formattingCarrier =
        disposition === "structured-field" ||
        (disposition !== null &&
          disposition !== "not-a-run" &&
          node.marks.some((mark) => mark.type.name === "runPropertyChange"))
          ? expandRunFormattingCarrier(node, pos)
          : null;
      if (formattingCarrier) {
        let changesById: Map<number, RunPropertyChange> | undefined;
        for (const representation of formattingCarrier.representations) {
          if (representation.role === "serialized-result") {
            derivedFormattingRepresentationPositions.add(
              representation.position,
            );
          }
          const changeMark = representation.node.marks.find(
            (mark) => mark.type.name === "runPropertyChange",
          );
          if (!changeMark) {
            continue;
          }
          for (const change of expectRunPropertyChangeMarkAttrs(changeMark)
            .changes) {
            changesById ??= new Map();
            if (!changesById.has(change.info.id)) {
              changesById.set(change.info.id, change);
            }
          }
        }
        if (changesById)
          listFormatting(
            changesById.values(),
            runFormattingCarrierReviewText(formattingCarrier),
            pos,
            pos + node.nodeSize,
          );
      } else if (disposition === "not-a-run") {
        // A drawing, a shape or a text box anchor is no editor run, but it
        // sits in a run of the model, and that run's tracked formatting is
        // a change of its own.
        const changeMark = node.marks.find(
          (mark) => mark.type.name === "runPropertyChange",
        );
        if (changeMark)
          listFormatting(
            expectRunPropertyChangeMarkAttrs(changeMark).changes,
            readerTextOf(node, noteReferences),
            pos,
            pos + node.nodeSize,
          );
      }
    }

    const insertionMark = node.marks.find(
      (mark) => mark.type === insertionType,
    );
    const deletionMark = node.marks.find((mark) => mark.type === deletionType);
    const mark = deletionMark ?? insertionMark;
    if (!mark || typeof mark.attrs["revisionId"] !== "number") {
      return undefined;
    }
    const deletedField = deletionMark && node.type.name === "structuredField";
    let text =
      node.type.name === "preservedXml"
        ? expectPreservedXmlAttrs(node).text
        : readerTextOf(node, noteReferences);
    if (deletionMark) {
      text = deletedField
        ? structuredFieldText(node)
        : (runFormattingInlineAtomResultText(node) ?? text);
    }
    const attrs = expectTrackedChangeMarkAttrs(mark);
    // Live edits carry two marks; parsed nested revisions carry one mark
    // and its ancestor path. Use the serializer's path in both forms.
    const pathLayers = [
      ...enclosingInsertionAncestors({
        insertionMark: deletionMark ? insertionMark : undefined,
        ancestors: attrs._docxRevisionAncestors ?? [],
        node,
      }),
      trackedRevisionLayerOf(mark, node),
    ];
    const layers = pathLayers.map((layer) => ({
      kind:
        layer.type === "insertion" || layer.type === "moveTo"
          ? ("insertion" as const)
          : ("deletion" as const),
      revision: {
        id: layer.revisionId,
        author: layer.author,
        date: layer.date ?? null,
      },
    }));
    for (const [
      layerIndex,
      { kind: layerKind, revision },
    ] of layers.entries()) {
      // Live marks are applied to the field and its result runs. The field
      // already contributes the whole result for those same revisions.
      if (
        deletedFieldScopes.some(({ layers: enclosingLayers }) =>
          enclosingLayers.some(
            (layer) =>
              layer.kind === layerKind && layer.revision.id === revision.id,
          ),
        )
      ) {
        continue;
      }
      const rowScope = rowRevisionScopes.at(-1);
      if (
        rowScope?.kind === layerKind &&
        !nestedTableRevisionCopies.has(revision.id) &&
        !nestedTableRevisionOriginals.has(revision.id) &&
        isTableRowRevisionCompanion({
          row: rowScope.change,
          candidate: revision,
        })
      ) {
        // The row's entry stands for this run's revision too, so its ids
        // reach a run mark minted under another id.
        fold(rowScope.key, [revision.id]);
        continue;
      }
      const path = `${currentBlockId ?? ""}:${JSON.stringify(pathLayers.slice(0, layerIndex + 1))}`;
      const previousKey = lastInlineGroupByPath.get(path);
      const previousRange =
        previousKey === undefined ? undefined : inlineRanges.get(previousKey);
      // A wrapper closes when its ancestor path changes or unmarked text
      // intervenes. Reusing its logical id later does not reopen that wrapper.
      const key =
        previousKey !== undefined &&
        previousRange &&
        transparentGap(previousRange.end, pos)
          ? previousKey
          : `${path}:${pos}`;
      lastInlineGroupByPath.set(path, key);
      const hyperlink = node.marks.find(
        (candidate) => candidate.type.name === "hyperlink",
      );
      const commentIds = node.marks.flatMap((candidate) => {
        const commentId = candidate.attrs["commentId"];
        return candidate.type.name === "comment" &&
          typeof commentId === "number"
          ? [commentId]
          : [];
      });
      const boundary: InlineBoundary = {
        hyperlink: hyperlink ? String(hyperlink.attrs["href"] ?? "") : null,
        comments: commentIds.toSorted((left, right) => left - right).join(","),
        revisionParents: JSON.stringify(pathLayers.slice(0, layerIndex)),
      };
      const range = inlineRanges.get(key);
      if (range) {
        range.end = pos + node.nodeSize;
        range.lastBoundary = boundary;
      } else {
        inlineRanges.set(key, {
          start: pos,
          end: pos + node.nodeSize,
          firstBoundary: boundary,
          lastBoundary: boundary,
        });
      }
      const existing = grouped.get(key);
      if (existing) {
        existing.text += text;
        continue;
      }
      grouped.set(key, {
        ...revision,
        type: layerKind,
        text,
        blockId: currentBlockId,
      });
    }
    if (deletedField) {
      deletedFieldScopes.push({ end: pos + node.nodeSize, layers });
    }
    return undefined;
  });

  if (nestedTableRevisionCopies.size > 0) {
    const keys = new Map<number, string>();
    for (const [key, change] of grouped) {
      switch (change.type) {
        case "insertion":
        case "deletion":
        case "formatting":
        case "paragraphMarkInserted":
        case "paragraphMarkDeleted":
        case "paragraphPropertiesChanged":
        case "tablePropertiesChanged":
        case "tablePropertyExceptionsChanged":
        case "rowPropertiesChanged":
        case "cellPropertiesChanged":
        case "rowInserted":
        case "rowDeleted":
        case "cellInserted":
        case "cellDeleted":
        case "cellMerged":
          keys.set(change.id, key);
          break;
      }
    }
    for (const [temporary, source] of nestedTableRevisionCopies) {
      const original = keys.get(source);
      const copy = keys.get(temporary);
      if (original === undefined || copy === undefined) continue;
      if (grouped.get(original)?.type !== grouped.get(copy)?.type) continue;
      fold(original, [temporary, ...(foldedIds.get(copy) ?? [])]);
      grouped.delete(copy);
    }
  }

  // OOXML assigns distinct physical ids when an inline revision crosses a
  // hyperlink or comment boundary. Keep its contiguous fragments actionable
  // as one logical change, without joining separate adjacent revisions.
  const groups: TrackedChangeGroup[] = [];
  let previousInline: { key: string; group: TrackedChangeGroup } | null = null;
  for (const [key, change] of grouped) {
    const range = inlineRanges.get(key);
    if (range !== undefined) {
      revisionRanges?.push({
        type: change.type,
        author: change.author,
        from: range.start,
        to: range.end,
      });
    }
    // Formatting is an independent revision stream: it cannot interrupt the
    // contiguous inline wrapper whose run carries the property revision.
    const previous = previousInline?.group;
    const previousRange =
      previousInline === null
        ? undefined
        : inlineRanges.get(previousInline.key);
    if (
      previous &&
      range &&
      previousRange &&
      previousRange.end <= range.start &&
      transparentGap(previousRange.end, range.start) &&
      previousRange.lastBoundary.revisionParents ===
        range.firstBoundary.revisionParents &&
      (previousRange.lastBoundary.hyperlink !== range.firstBoundary.hyperlink ||
        previousRange.lastBoundary.comments !== range.firstBoundary.comments ||
        previousRange.end !== range.start) &&
      (change.type === "insertion" || change.type === "deletion") &&
      previous.change.type === change.type &&
      previous.change.author === change.author &&
      previous.change.date === change.date &&
      previous.change.blockId === change.blockId
    ) {
      previous.change.text += change.text;
      previous.ids.push(change.id, ...(foldedIds.get(key) ?? []));
      previousRange.end = range.end;
      previousRange.lastBoundary = range.lastBoundary;
      continue;
    }
    const group = {
      change: { ...change, part: FOLIO_BODY_PART },
      ids: [
        change.id,
        ...[...(foldedIds.get(key) ?? [])].filter((id) => id !== change.id),
      ],
    };
    groups.push(group);
    if (range) {
      previousInline = { key, group };
    }
  }
  return groups;
};

const getTrackedChangesFromProjectedDoc = (
  doc: PMNode,
  blockStarts: ReadonlyMap<number, string> | null,
  part: FolioReviewPart = FOLIO_BODY_PART,
): FolioReviewChange[] =>
  getTrackedChangeGroupsFromProjectedDoc(doc, blockStarts).map(({ change }) =>
    // Each group holds a change of its own, read for this call.
    Object.assign(change, { part }),
  );

/** Read revisions from the exact immutable document that produced a snapshot. */
export const getTrackedChangesFromSnapshot = (
  snapshot: FolioAIEditSnapshot,
  part: FolioReviewPart = FOLIO_BODY_PART,
): FolioReviewChange[] =>
  getTrackedChangesFromProjectedDoc(
    sourceDocumentOf(snapshot),
    blockStartIdsFromSnapshot(snapshot),
    part,
  );

/**
 * The tracked changes present in the body, read from inline marks and
 * structural node attributes. Adjacent runs sharing a revision wrapper path
 * fold into one entry; interrupted or differently nested wrappers stay separate.
 *
 * A tracked row insertion or deletion marks the row AND every run in its
 * cells, and can mark its cell paragraphs' marks. It is one change, so those
 * marks fold into the row's entry rather than reporting a second time.
 */
export const getTrackedChangesFromDoc = (doc: PMNode): FolioReviewChange[] =>
  getTrackedChangesFromProjectedDoc(doc, blockStartIdsFromDoc(doc));

/** {@link getTrackedChangesFromDoc} for the story `doc` holds as `part`. */
export const getTrackedChangesFromPartDoc = (
  doc: PMNode,
  part: FolioReviewPart,
): FolioReviewChange[] =>
  getTrackedChangesFromProjectedDoc(doc, blockStartIdsFromDoc(doc), part);

export const getOwnedRevisionRanges = (doc: PMNode): OwnedRevisionRange[] => {
  const ranges: OwnedRevisionRange[] = [];
  getTrackedChangeGroupsFromProjectedDoc(
    doc,
    blockStartIdsFromDoc(doc),
    ranges,
  );
  return ranges;
};

/** Listed body changes together with the physical records each represents. */
export const trackedChangeGroups = (doc: PMNode) =>
  getTrackedChangeGroupsFromProjectedDoc(doc, blockStartIdsFromDoc(doc));

/**
 * The members each physical id resolves with. A decision takes every record
 * under an id, so groups sharing one (a change a content control interrupts is
 * listed on both sides of it) are decided together.
 */
const membersById = (groups: readonly TrackedChangeGroup[]) => {
  const byId = new Map<number, number[]>();
  for (const { ids } of groups) {
    const [known] = ids.map((id) => byId.get(id));
    if (known !== undefined && ids.every((id) => byId.get(id) === known))
      continue;
    const members = [...new Set(ids.flatMap((id) => byId.get(id) ?? [id]))];
    for (const id of members) byId.set(id, members);
  }
  return byId;
};

/**
 * The physical revision ids behind each listed change that `ids` name, one
 * group per change. An inline change split by markup is one entry of the
 * change list over several ids, as is a marked row with the run marks it
 * folds, and any of them resolves the whole change. An id no change lists
 * stands alone.
 */
export const getTrackedChangeGroupsForIds = (
  doc: PMNode,
  ids: readonly number[],
): number[][] => {
  if (ids.length === 0) return [];
  const groups = trackedChangeGroups(doc);
  const byId = membersById(groups);
  const out: number[][] = [];
  const taken = new Set<number>();
  for (const id of ids) {
    if (taken.has(id)) continue;
    const members = byId.get(id) ?? [id];
    for (const member of members) taken.add(member);
    out.push([...members]);
  }
  return out;
};

/** Physical members of each listed revision, including repeated display IDs. */
export const listedRevisionGroups = (doc: PMNode) => {
  const groups = trackedChangeGroups(doc);
  const byId = membersById(groups);
  return groups.map(({ change: { id } }) => ({
    id,
    groupIds: byId.get(id) ?? panic("A listed revision must carry its own id."),
  }));
};

/**
 * The paragraph property changes that belong to one of `ids` (a tracked
 * merge's property change, decided with its paragraph-mark deletion).
 */
const belongingPropertyChangeIds = (
  doc: PMNode,
  ids: readonly number[],
): number[] => {
  const owners = new Set(ids);
  const out: number[] = [];
  doc.descendants((node) => {
    if (node.type.name !== "paragraph") return true;
    for (const { info, resolvesWith } of expectParagraphAttrs(node)
      ._propertyChanges ?? [])
      if (
        resolvesWith !== undefined &&
        owners.has(resolvesWith) &&
        !owners.has(info.id)
      ) {
        owners.add(info.id);
        out.push(info.id);
      }
    return false;
  });
  return out;
};

/**
 * Physical revision ids behind an inline change split by markup, with the
 * property changes that belong to it.
 */
export const getTrackedChangeGroupIdsFromDoc = (
  doc: PMNode,
  id: number,
): number[] => {
  const group = getTrackedChangeGroupsForIds(doc, [id]).at(0) ?? [id];
  return [...group, ...belongingPropertyChangeIds(doc, group)];
};

/** @internal Read revision statistics without paying for an unrelated block projection. */
export const getTrackedChangeStatsFromDoc = (
  doc: PMNode,
): { highestId: number; present: boolean; ids: readonly number[] } => {
  let highestId = 0;
  const revisionIds = new Set<number>();
  const groups = getTrackedChangeGroupsFromProjectedDoc(doc, null);
  for (const { ids } of groups) {
    for (const id of ids) {
      highestId = Math.max(highestId, id);
      revisionIds.add(id);
    }
  }
  return { highestId, present: groups.length > 0, ids: [...revisionIds] };
};

/**
 * The comment anchors present in the body, read from the `comment` mark the
 * editor renders. Each entry carries the anchored text and containing block id;
 * ranges for one comment id within the body fold into a single anchor.
 */
export const getCommentAnchorsFromDoc = (doc: PMNode): FolioCommentAnchor[] => {
  const commentType = doc.type.schema.marks["comment"];
  if (!commentType) {
    return [];
  }
  const blockStarts = blockStartIdsFromDoc(doc);
  const ranges = new Map<
    number,
    { blockId: string | null; start: number; end: number }
  >();
  const noteReferences = collectNoteReferenceLabels(doc);
  let currentBlockId: string | null = null;
  let bodyText = "";

  // OOXML stores one continuous range per comment id, including unmarked
  // tracked runs and paragraphs between its first and last marked text.
  doc.descendants((node, pos) => {
    if (node.isTextblock) {
      currentBlockId = blockStarts.get(pos) ?? null;
      return true;
    }
    for (const commentId of commentAnchorIdsForNode(node)) {
      if (!ranges.has(commentId)) {
        ranges.set(commentId, {
          blockId: currentBlockId,
          start: bodyText.length,
          end: bodyText.length,
        });
      }
    }
    // An inline atom reads as the block text reads it: a field as its result,
    // a line break or a tab as its character, so a quote taken from a block
    // reads back as quoted. A field with its result in runs adds them as its
    // children, but a comment over the field marks the field, not them.
    const isStructuredField = node.type.name === "structuredField";
    const atomText = isStructuredField
      ? structuredFieldText(node)
      : runFormattingInlineAtomCleanText(node);
    if (!node.isInline || (node.text === undefined && atomText === null)) {
      return undefined;
    }
    const text =
      node.text === undefined
        ? (atomText ?? "")
        : readerTextOf(node, noteReferences);
    const end = bodyText.length + text.length;
    for (const mark of node.marks) {
      if (
        mark.type !== commentType ||
        typeof mark.attrs["commentId"] !== "number"
      ) {
        continue;
      }
      const commentId = mark.attrs["commentId"];
      const range = ranges.get(commentId);
      if (range) {
        range.end = end;
        range.blockId ??= currentBlockId;
      } else {
        ranges.set(commentId, {
          blockId: currentBlockId,
          start: bodyText.length,
          end,
        });
      }
    }
    if (!isStructuredField) bodyText += text;
    return undefined;
  });

  return [...ranges].map(([commentId, { blockId, start, end }]) => ({
    commentId,
    blockId,
    quote: bodyText.slice(start, end),
  }));
};

/** Range comments with covered editor content outside `blockId`. */
export const rangeCommentIdsCoveredOutsideBlock = (
  doc: PMNode,
  blockId: string,
): ReadonlySet<number> => {
  const commentType = doc.type.schema.marks["comment"];
  if (!commentType) return new Set();
  const blockStarts = blockStartIdsFromDoc(doc);
  const target = blockId.toUpperCase();
  const outside = new Set<number>();
  let currentBlockId: string | null = null;
  doc.descendants((node, pos) => {
    if (node.isTextblock) {
      currentBlockId = blockStarts.get(pos) ?? null;
      return true;
    }
    if (currentBlockId?.toUpperCase() === target) return undefined;
    for (const mark of node.marks)
      if (
        mark.type === commentType &&
        typeof mark.attrs["commentId"] === "number" &&
        mark.attrs["point"] !== true
      )
        outside.add(mark.attrs["commentId"]);
    return undefined;
  });
  return outside;
};
