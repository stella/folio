/**
 * Helpers shared by the adapters' AI-edit imperative API methods (React and
 * Vue both resolve block/revision ranges through here, so the behavior can
 * never drift).
 *
 * Framework-neutral so the bounds-checking logic that protects
 * `TextSelection.between` from "endpoint not pointing into a node with
 * inline content" can be unit-tested without spinning up a real PM view.
 */

import type { Node as PMNode } from "prosemirror-model";

import { findParagraphByParaId } from "../prosemirror/utils/findParagraphByParaId";
import {
  getFolioParaIdFromBlockId,
  getSequentialFolioBlockIdIndex,
} from "../types/block-id";
import { canonicalHexId } from "../utils/hexId";
import { buildCleanBlockText, resolveCleanTextRange } from "./clean-text";
import {
  collectNoteReferenceLabels,
  createFolioAIEditSnapshot,
  hashFolioAIBlockText,
  isFolioAIContentBlock,
} from "./snapshot";
import type {
  FolioAIBlockAnchor,
  FolioAIEditSnapshot,
  FolioAITextRangeHandle,
} from "./types";

export type DocPositionRange = { from: number; to: number };

type ResolveFolioAIBlockRangeOptions = {
  blockId: string;
  doc: PMNode;
  snapshot?: FolioAIEditSnapshot | null | undefined;
};

export const resolveFolioAIBlockRange = ({
  blockId: recordedId,
  doc,
  snapshot,
}: ResolveFolioAIBlockRangeOptions): DocPositionRange | null => {
  const blockId = canonicalHexId(recordedId);
  const paraId = getFolioParaIdFromBlockId(blockId);
  if (paraId !== null) {
    const liveRange = findParagraphByParaId(doc, paraId);
    if (liveRange !== null) {
      return { from: liveRange.from, to: liveRange.to };
    }
  }

  const resolvedSnapshot = snapshot ?? createFolioAIEditSnapshot(doc);
  // A plain indexed lookup resolves "__proto__" to Object.prototype instead
  // of undefined, which then passes the `!anchor` check below with no
  // `from`/`to` fields and yields NaN positions. Require an own property
  // before trusting the lookup.
  const anchor = Object.hasOwn(resolvedSnapshot.anchors, blockId)
    ? resolvedSnapshot.anchors[blockId]
    : resolveSequentialBlockAnchor(blockId, resolvedSnapshot);
  if (!anchor) {
    return null;
  }
  return clampRangeToDocSize(doc.content.size, anchor);
};

type ResolveFolioAITextRangeOptions = {
  range: FolioAITextRangeHandle;
  doc: PMNode;
  snapshot?: FolioAIEditSnapshot | null | undefined;
};

/** Resolve and validate a stable text-range handle against the live document. */
export const resolveFolioAITextRange = ({
  range,
  doc,
  snapshot,
}: ResolveFolioAITextRangeOptions): DocPositionRange | null => {
  const blockRange = resolveFolioAIBlockRange({
    blockId: range.blockId,
    doc,
    snapshot,
  });
  if (blockRange === null) {
    return null;
  }
  const blockNode = doc.nodeAt(blockRange.from);
  if (!blockNode?.isTextblock) {
    return null;
  }

  const cleanBlock = buildCleanBlockText(blockNode, blockRange.from, {
    fieldResults: "text",
    noteReferences: collectNoteReferenceLabels(doc),
  });
  const resolved = resolveCleanTextRange({
    cleanBlock,
    startOffset: range.startOffset,
    endOffset: range.endOffset,
  });
  if (resolved === null) {
    return null;
  }
  const selectedText = cleanBlock.text.slice(
    range.startOffset,
    range.endOffset,
  );
  if (hashFolioAIBlockText(selectedText) !== range.selectedTextHash) {
    return null;
  }
  return clampRangeToDocSize(doc.content.size, resolved);
};

type ResolvePassageRangeOptions = {
  blockId: string;
  text: string;
  doc: PMNode;
  snapshot?: FolioAIEditSnapshot | null | undefined;
};

/**
 * Resolve a free-text passage inside a block to a `{ from, to }` PM range.
 *
 * First resolves the block the same way {@link resolveFolioAIBlockRange} does
 * (live paraId lookup, then snapshot/seq fallback). Then matches `text` against
 * the block's post-tracked-changes clean text (so the offsets it finds still
 * map back to live PM positions on a doc with pending redlines) and maps the
 * match back through the clean-text `offsets`.
 *
 * Matching normalizes whitespace runs in the needle to `\s+` (typography inserts
 * non-breaking / narrow spaces that the caller's quoted text won't reproduce
 * exactly) and tries case-sensitive first, then case-insensitive; the first
 * match wins. Returns null when the block does not resolve, is not a textblock,
 * the needle is empty, or the text does not occur in the block.
 */
export const resolvePassageRange = ({
  blockId,
  text,
  doc,
  snapshot,
}: ResolvePassageRangeOptions): DocPositionRange | null => {
  const blockRange = resolveFolioAIBlockRange({ blockId, doc, snapshot });
  if (blockRange === null) {
    return null;
  }
  const blockNode = doc.nodeAt(blockRange.from);
  if (!blockNode?.isTextblock) {
    return null;
  }

  const needleSource = buildPassageNeedleSource(text);
  if (needleSource === null) {
    return null;
  }

  const cleanBlock = buildCleanBlockText(blockNode, blockRange.from, {
    fieldResults: "text",
    noteReferences: collectNoteReferenceLabels(doc),
  });
  const match = matchPassage(cleanBlock.text, needleSource);
  if (match === null) {
    return null;
  }

  const resolved = resolveCleanTextRange({
    cleanBlock,
    startOffset: match.start,
    endOffset: match.end,
  });
  if (resolved === null) {
    return null;
  }
  return clampRangeToDocSize(doc.content.size, resolved);
};

/**
 * Turn a caller-supplied passage into a regex source that tolerates whitespace
 * variance. The needle is trimmed first (quoted passages routinely carry
 * accidental leading/trailing whitespace that the block text won't reproduce),
 * then regex metacharacters are escaped so the literal text matches, then
 * whitespace runs collapse to `\s+` (mirrors the anonymization matcher).
 * Returns null for empty / whitespace-only input so an empty needle can never
 * match at offset 0 and paint a zero-width highlight.
 */
const buildPassageNeedleSource = (text: string): string | null => {
  const trimmed = text.trim();
  if (trimmed.length === 0) {
    return null;
  }
  return trimmed
    .replaceAll(/[\\^$.*+?()[\]{}|]/gu, "\\$&")
    .replaceAll(/\s+/gu, "\\s+");
};

type PassageMatch = { start: number; end: number };

/**
 * Case-sensitive match first, then case-insensitive fallback. The first hit in
 * each pass wins; `index` and length are clean-text offsets the caller maps back
 * through `offsets`.
 */
const matchPassage = (
  haystack: string,
  needleSource: string,
): PassageMatch | null => {
  for (const flags of ["u", "iu"]) {
    const match = new RegExp(needleSource, flags).exec(haystack);
    if (match !== null) {
      return { start: match.index, end: match.index + match[0].length };
    }
  }
  return null;
};

/**
 * Resolve a `seq-NNNN` fallback id by document position.
 *
 * A sequential id is only minted for a paragraph the source DOCX left
 * without a `w14:paraId`. The live editor's `ParaIdAllocator` fills
 * that gap with a fresh random hex paraId, so a snapshot of the live
 * document keys the block by that hex and never reproduces the
 * server's `seq-NNNN`: the direct anchor lookup misses, and a
 * paraId-based live lookup can't match either (no node carries a
 * `seq-` paraId). The seq number is the block's 1-based position in
 * the non-empty-block walk the server extractor and
 * `createFolioAIEditSnapshot` share.
 *
 * That walk is not the snapshot's `blocks` array: `blocks` also holds
 * the document's blank paragraphs, which the seq sequence does not
 * count. So the position is counted here over the blocks that carry
 * text, which is what the number means.
 */
export const resolveSequentialBlockAnchor = (
  blockId: string,
  snapshot: FolioAIEditSnapshot,
): FolioAIBlockAnchor | undefined => {
  const index = getSequentialFolioBlockIdIndex(blockId);
  if (index === null) {
    return undefined;
  }
  let remaining = index;
  for (const block of snapshot.blocks) {
    if (!isFolioAIContentBlock(block)) {
      continue;
    }
    remaining -= 1;
    if (remaining === 0) {
      return snapshot.anchors[block.id];
    }
  }
  return undefined;
};

/**
 * Clamp a `{from, to}` pair so both endpoints fit inside a document of
 * `docSize` (in PM content positions). Block-boundary snapshots and stale
 * range data sometimes produce a `to` one past the last inline position;
 * `view.state.doc.resolve(...)` rejects that with
 * "Position … out of range", and `TextSelection.between` doesn't help — it
 * needs *valid* resolved positions. Clamping before resolution is the cheap
 * defensive step.
 *
 * Order is preserved: if both endpoints exceed `docSize`, the returned
 * `from` may equal `to`, yielding a cursor selection at the doc end.
 */
export function clampRangeToDocSize(
  docSize: number,
  range: DocPositionRange,
): DocPositionRange {
  return {
    from: Math.min(Math.max(range.from, 0), docSize),
    to: Math.min(Math.max(range.to, 0), docSize),
  };
}
