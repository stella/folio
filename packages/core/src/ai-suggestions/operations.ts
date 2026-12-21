/**
 * AI suggestions as a document-operation batch.
 *
 * A host applies the batch through its editor's `applyDocumentOperations`,
 * so the session that owns the document makes every change and mints its
 * revision ids. Each suggestion becomes one `replaceRange` over the block
 * text it names, guarded by that block's content hash; a suggestion that
 * cannot become one is returned stale with its reason, never dropped.
 */

import type { Node as PMNode } from "prosemirror-model";

import { resolveFolioAITextRange } from "../ai-edits/blockRange";
import { buildCleanBlockText } from "../ai-edits/clean-text";
import {
  collectNoteReferenceLabels,
  createFolioAIEditSnapshot,
  createFolioAITextRangeHandle,
} from "../ai-edits/snapshot";
import type { FolioAIEditSnapshot } from "../ai-edits/types";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationBatch,
} from "../document-operations";
import { resolveSuggestionAnchor } from "./conflict";
import type { AISuggestion, AISuggestionApplyMode } from "./types";

export const SUGGESTION_STALE_REASON: {
  readonly notFound: "notFound";
  readonly overlapsEarlier: "overlapsEarlier";
  readonly notInOneParagraph: "notInOneParagraph";
  readonly unchanged: "unchanged";
} = {
  /** The suggestion's text is no longer where it was, nor uniquely nearby. */
  notFound: "notFound",
  /** Its range meets one an earlier suggestion in the list takes. */
  overlapsEarlier: "overlapsEarlier",
  /** Its range is no stretch of one paragraph's text a range can name. */
  notInOneParagraph: "notInOneParagraph",
  /** It suggests the text already there. */
  unchanged: "unchanged",
} as const;

export type SuggestionStaleReason =
  (typeof SUGGESTION_STALE_REASON)[keyof typeof SUGGESTION_STALE_REASON];

export type StaleSuggestion = {
  suggestionId: string;
  reason: SuggestionStaleReason;
};

export type SuggestionOperations = {
  /** The snapshot the batch's ranges and hashes were read from. */
  snapshot: FolioAIEditSnapshot;
  /** One operation per suggestion that can apply, its id the suggestion's. */
  batch: FolioDocumentOperationBatch;
  /** Every other suggestion, in the order given. */
  stale: StaleSuggestion[];
};

type ParagraphRange = {
  blockId: string;
  text: string;
  startOffset: number;
  endOffset: number;
  replace: string;
  /** The document range the operation rewrites, for the overlap check. */
  from: number;
  to: number;
};

type ResolvedParagraphRange =
  | { type: "resolved"; range: ParagraphRange }
  | { type: "stale"; reason: SuggestionStaleReason };

/**
 * The block text a suggestion's document range covers. A pure insertion
 * takes the character beside it along, rewritten to itself plus the new
 * text: a replacement marks only what it changes, so the redline holds the
 * insertion alone.
 */
const paragraphRange = ({
  doc,
  snapshot,
  suggestion,
}: {
  doc: PMNode;
  snapshot: FolioAIEditSnapshot;
  suggestion: AISuggestion;
}): ResolvedParagraphRange => {
  const anchor = resolveSuggestionAnchor(doc, suggestion);
  if (anchor === null)
    return { type: "stale", reason: SUGGESTION_STALE_REASON.notFound };
  const unaddressable = {
    type: "stale",
    reason: SUGGESTION_STALE_REASON.notInOneParagraph,
  } as const;
  const block = Object.values(snapshot.anchors).find(
    ({ from, to }) => from < anchor.from && anchor.to < to,
  );
  const blockNode = block === undefined ? null : doc.nodeAt(block.from);
  if (block === undefined || !blockNode?.isTextblock) return unaddressable;
  const clean = buildCleanBlockText(blockNode, block.from, {
    fieldResults: "text",
    noteReferences: collectNoteReferenceLabels(doc),
  });
  const startOffset = clean.offsets.indexOf(anchor.from);
  const endOffset = clean.offsets.lastIndexOf(anchor.to);
  if (startOffset === -1 || endOffset < startOffset) return unaddressable;
  const { text } = clean;
  if (anchor.from < anchor.to)
    return {
      type: "resolved",
      range: {
        blockId: block.id,
        text,
        startOffset,
        endOffset,
        replace: suggestion.suggestedText,
        from: anchor.from,
        to: anchor.to,
      },
    };
  // An insertion into an empty paragraph has no character to take along.
  if (text.length === 0) return unaddressable;
  const before = startOffset > 0;
  const neighbourStart = before ? startOffset - 1 : startOffset;
  const neighbour = text.slice(neighbourStart, neighbourStart + 1);
  const from = clean.offsets[neighbourStart];
  const to = clean.offsets[neighbourStart + 1];
  if (from === undefined || to === undefined) return unaddressable;
  return {
    type: "resolved",
    range: {
      blockId: block.id,
      text,
      startOffset: neighbourStart,
      endOffset: neighbourStart + 1,
      replace: before
        ? neighbour + suggestion.suggestedText
        : suggestion.suggestedText + neighbour,
      from,
      to,
    },
  };
};

/** Two document ranges share a position. */
const meets = (
  a: { from: number; to: number },
  b: { from: number; to: number },
): boolean => a.from < b.to && b.from < a.to;

type SuggestionOperationsOptions = {
  doc: PMNode;
  suggestions: readonly AISuggestion[];
  mode: AISuggestionApplyMode;
};

/**
 * The batch that applies `suggestions` to `doc`. Overlap is decided in the
 * order given: a suggestion meeting the range of one before it is stale.
 */
export const suggestionOperations = ({
  doc,
  suggestions,
  mode,
}: SuggestionOperationsOptions): SuggestionOperations => {
  const snapshot = createFolioAIEditSnapshot(doc);
  const operations: FolioDocumentOperation[] = [];
  const taken: { from: number; to: number }[] = [];
  const stale: StaleSuggestion[] = [];
  for (const suggestion of suggestions) {
    if (suggestion.suggestedText === suggestion.originalText) {
      stale.push({
        suggestionId: suggestion.id,
        reason: SUGGESTION_STALE_REASON.unchanged,
      });
      continue;
    }
    const resolved = paragraphRange({ doc, snapshot, suggestion });
    if (resolved.type === "stale") {
      stale.push({ suggestionId: suggestion.id, reason: resolved.reason });
      continue;
    }
    const { range } = resolved;
    const handle = createFolioAITextRangeHandle(range);
    const hash = snapshot.anchors[range.blockId]?.contentHash;
    if (
      handle === null ||
      hash === undefined ||
      resolveFolioAITextRange({ range: handle, doc, snapshot }) === null
    ) {
      stale.push({
        suggestionId: suggestion.id,
        reason: SUGGESTION_STALE_REASON.notInOneParagraph,
      });
      continue;
    }
    if (taken.some((earlier) => meets(earlier, range))) {
      stale.push({
        suggestionId: suggestion.id,
        reason: SUGGESTION_STALE_REASON.overlapsEarlier,
      });
      continue;
    }
    taken.push(range);
    operations.push({
      id: suggestion.id,
      type: "replaceRange",
      range: handle,
      replace: range.replace,
      precondition: { blockContentHash: hash },
    });
  }
  return {
    snapshot,
    batch: {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      operations,
      mode,
    },
    stale,
  };
};
