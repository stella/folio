/**
 * Paragraph restorations against concurrent edits of the same paragraph.
 *
 * A restoration (`replaceInline`, and each anchor paragraph of
 * `restoreCommentState`) states a paragraph's whole content before and after
 * it, but changes only one stretch of it: its span, the leaves between the
 * longest common prefix and the longest common suffix of the two contents,
 * where leaves compare with the records holding them. An edit lying outside
 * the span passes it: the edit's positions after the span move by the width
 * the restoration changes, and the restoration rebased over the edit states
 * the contents the edit leaves on either side. An edit reaching into the
 * span conflicts with it. A comment anchored in the paragraph is such an
 * edit too: its anchor's ends are zero-width leaves at two gaps (one for a
 * point), and it passes when neither lies strictly inside the span.
 */

import { Result } from "better-result";

import { NO_READER_CAPTURES } from "../../model/content";
import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { storyBody, storyParagraphs } from "../blocks";
import { structurallyEqual } from "../equality";
import { gapBeforeAll } from "../gaps";
import { idKey, slotKey } from "../ids";
import {
  compareGaps,
  type Gap,
  type InlineNode,
  leafSpans,
  spanningRecords,
} from "../leaves";
import {
  DOCUMENT_OP_REFUSAL_REASONS,
  type DocumentOpRefusalReason,
} from "../refusal";
import { identitySlots } from "../slots";
import {
  type CommentAnchor,
  type CreateCommentOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type OpStory,
  type ReplaceInlineOp,
  type TextPosition,
} from "../types";
import { sameStory } from "./address";
import { BATCH_REJECTION_REASONS, BatchRejection } from "./envelope";
import { isInlineInsertion, sameParagraph } from "./points";

/**
 * Where a restoration changes a paragraph: from `from` up to `to` in the
 * content it expects, and up to `restoredTo` in the content it gives.
 */
export type RestoredSpan = { from: Gap; to: Gap; restoredTo: Gap };

type Unit = {
  /** A character of run text, or the whole leaf. */
  leaf: { char: string } | { node: InlineNode };
  /** The records holding the unit, outermost first; a character's text last. */
  ancestors: readonly InlineNode[];
  before: Gap;
  after: Gap;
};

const units = (content: readonly InlineNode[]): Unit[] =>
  leafSpans(content).flatMap(({ node, ancestors, before, after }): Unit[] => {
    if (node.type !== "text" || node.text.length <= 1)
      return [
        node.type === "text"
          ? {
              leaf: { char: node.text },
              ancestors: [...ancestors, node],
              before,
              after,
            }
          : { leaf: { node }, ancestors, before, after },
      ];
    // Offsets count UTF-16 code units, so a character here is one unit.
    const holders = [...ancestors, node];
    const { text } = node;
    return Array.from({ length: text.length }, (_, index): Unit => ({
      leaf: { char: text.charAt(index) },
      ancestors: holders,
      before:
        index === 0
          ? before
          : { offset: before.offset + index, zeroWidthBefore: 0 },
      after:
        index === text.length - 1
          ? after
          : { offset: before.offset + index + 1, zeroWidthBefore: 0 },
    }));
  });

/** A record's fields other than its children, and a text's other than its text. */
const ownFields = (node: InlineNode): Record<string, unknown> =>
  Object.fromEntries(
    Object.entries(node).filter(
      ([key]) =>
        key !== (node.type === "hyperlink" ? "children" : "content") &&
        !(node.type === "text" && key === "text"),
    ),
  );

/**
 * Whether two units are the same leaf held by alike records, with the same
 * record boundaries against their neighbours on one side.
 */
const sameUnit = (
  left: Unit,
  right: Unit,
  leftNeighbour: Unit | undefined,
  rightNeighbour: Unit | undefined,
): boolean =>
  ("char" in left.leaf
    ? "char" in right.leaf && left.leaf.char === right.leaf.char
    : "node" in right.leaf &&
      structurallyEqual(left.leaf.node, right.leaf.node)) &&
  left.ancestors.length === right.ancestors.length &&
  left.ancestors.every((record, level) => {
    const other = right.ancestors[level];
    return (
      other !== undefined &&
      record.type === other.type &&
      structurallyEqual(ownFields(record), ownFields(other)) &&
      (leftNeighbour?.ancestors[level] === record) ===
        (rightNeighbour?.ancestors[level] === other)
    );
  });

const START: Gap = { offset: 0, zeroWidthBefore: 0 };

/** The gap before unit `index`, or after the last unit. */
const gapAt = (list: readonly Unit[], index: number): Gap =>
  list[index]?.before ?? list.at(-1)?.after ?? START;

/** Whether two units are the same leaf, whatever records hold them. */
const sameLeaf = (left: Unit, right: Unit): boolean =>
  structurallyEqual(left.leaf, right.leaf);

/**
 * The span a restoration of `expected` to `content` changes: the stretch
 * between their longest common prefix and longest common suffix of units,
 * the suffix taking only what the prefix leaves. A change in a record's own
 * fields alone spans that record's leaves; a change of record boundaries
 * alone is an empty span at the boundary. With `sameLeaf` the records count
 * for nothing: the span is what the restoration does to the text.
 */
export const restoredSpan = (
  expected: readonly ParagraphContent[],
  content: readonly ParagraphContent[],
  same: typeof sameUnit = sameUnit,
): RestoredSpan => {
  const before = units(expected);
  const after = units(content);
  let prefix = 0;
  while (
    prefix < before.length &&
    prefix < after.length &&
    same(
      before[prefix] as Unit,
      after[prefix] as Unit,
      before[prefix - 1],
      after[prefix - 1],
    )
  )
    prefix += 1;
  const room = Math.min(before.length, after.length) - prefix;
  let suffix = 0;
  while (
    suffix < room &&
    same(
      before[before.length - 1 - suffix] as Unit,
      after[after.length - 1 - suffix] as Unit,
      before[before.length - suffix],
      after[after.length - suffix],
    )
  )
    suffix += 1;
  return {
    from: gapAt(before, prefix),
    to: gapAt(before, before.length - suffix),
    restoredTo: gapAt(after, after.length - suffix),
  };
};

/** What a restoration does to the text of its paragraph. */
export const restoredText = ({
  expected,
  content,
}: ReplaceInlineOp): RestoredSpan => restoredSpan(expected, content, sameLeaf);

const sameLeaves = (left: readonly Unit[], right: readonly Unit[]): boolean =>
  left.length === right.length &&
  left.every((unit, index) => {
    const other = right[index];
    return other !== undefined && sameLeaf(unit, other);
  });

/**
 * Where a caret in a restored paragraph lands: unmoved before the text the
 * restoration changes, past it after. Undefined inside.
 */
export const caretPastRestoration = (
  point: TextPosition,
  op: ReplaceInlineOp,
): TextPosition | undefined => {
  const { from, to, restoredTo } = restoredText(op);
  const gap = gapBeforeAll(point);
  if (compareGaps(gap, from) <= 0) return point;
  if (compareGaps(gap, to) < 0) return undefined;
  const offset = point.offset + restoredTo.offset - to.offset;
  // At the end of the changed text the zero-width leaves before the caret are
  // the ones the restoration leaves there.
  return point.offset === to.offset && point.zeroWidthBefore !== undefined
    ? {
        ...point,
        offset,
        zeroWidthBefore:
          point.zeroWidthBefore -
          to.zeroWidthBefore +
          restoredTo.zeroWidthBefore,
      }
    : { ...point, offset };
};

type RestoreMapping = {
  span: RestoredSpan;
  emptyGap: Gap | undefined;
  /**
   * Of a span that is not empty, whether the restoration leaves the
   * identified records across each of its edges as they were.
   */
  keptEdges: { from: boolean; to: boolean };
};

/**
 * A position outside a restoration moves past its span. At an empty span,
 * preserve the source gap's identified containers; refuse if neither edge does.
 * At an edge of another span, the edge must keep its identified containers:
 * a restoration that moves where an identified record starts or ends there
 * changes that edge as well.
 */
const pastSpan = (
  point: TextPosition,
  { span, emptyGap, keptEdges }: RestoreMapping,
): TextPosition | undefined => {
  const gap = gapBeforeAll(point);
  if (
    compareGaps(gap, span.from) === 0 &&
    compareGaps(span.from, span.to) === 0
  )
    return emptyGap === undefined ? undefined : { ...point, ...emptyGap };
  if (compareGaps(gap, span.from) === 0 && !keptEdges.from) return undefined;
  if (compareGaps(gap, span.from) <= 0) return point;
  if (compareGaps(gap, span.to) < 0) return undefined;
  if (compareGaps(gap, span.to) === 0 && !keptEdges.to) return undefined;
  if (gap.offset === span.to.offset)
    return {
      ...point,
      offset: span.restoredTo.offset,
      zeroWidthBefore:
        gap.zeroWidthBefore -
        span.to.zeroWidthBefore +
        span.restoredTo.zeroWidthBefore,
    };
  return {
    ...point,
    offset: point.offset + span.restoredTo.offset - span.to.offset,
  };
};

/** Whether a range's leaves reach into the span's. */
const reaches = (
  from: TextPosition,
  to: TextPosition,
  span: RestoredSpan,
): boolean =>
  compareGaps(gapBeforeAll(from), span.to) < 0 &&
  compareGaps(span.from, gapBeforeAll(to)) < 0;

/** Whether two addresses name one paragraph, ids compared as the footprint compares them. */
const oneParagraph = (
  left: { story: OpStory; blockId: string },
  right: { story: OpStory; blockId: string },
): boolean =>
  sameStory(left.story, right.story) &&
  idKey(left.blockId) === idKey(right.blockId);

/** A comment whose anchor lies in one paragraph. */
type ParagraphComment = CreateCommentOp & {
  anchor: Extract<CommentAnchor, { kind: "range" | "point" }>;
};

/** The edits a restoration passes: they edit one paragraph by position. */
type ParagraphEdit =
  | Extract<
      DocumentOp,
      {
        type:
          | typeof DOCUMENT_OP_TYPES.INSERT_TEXT
          | typeof DOCUMENT_OP_TYPES.INSERT_CONTENT
          | typeof DOCUMENT_OP_TYPES.SPLIT_INLINE
          | typeof DOCUMENT_OP_TYPES.JOIN_INLINE
          | typeof DOCUMENT_OP_TYPES.DELETE_RANGE
          | typeof DOCUMENT_OP_TYPES.SET_RUN_PROPS;
      }
    >
  | ParagraphComment;

const paragraphComment = (
  op: CreateCommentOp,
): ParagraphComment | undefined => {
  const { anchor } = op;
  switch (anchor.kind) {
    case "point":
      return { ...op, anchor };
    case "range":
      return sameParagraph(anchor.from, anchor.to)
        ? { ...op, anchor }
        : undefined;
    case "reply":
    case "revision":
      return undefined;
  }
};

const paragraphEdit = (op: DocumentOp): ParagraphEdit | undefined => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
      return op;
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
      return isInlineInsertion(op) ? op : undefined;
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      return sameParagraph(op.from, op.to) ? op : undefined;
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
      return paragraphComment(op);
    default:
      return undefined;
  }
};

const editedParagraph = (edit: ParagraphEdit): TextPosition => {
  if (edit.type !== DOCUMENT_OP_TYPES.CREATE_COMMENT)
    return "at" in edit ? edit.at : edit.from;
  return edit.anchor.kind === "point" ? edit.anchor.at : edit.anchor.from;
};

/** The edit's positions moved past the span; undefined when it reaches into it. */
const editPast = (
  edit: ParagraphEdit,
  mapping: RestoreMapping,
): ParagraphEdit | undefined => {
  const { span } = mapping;
  if (edit.type === DOCUMENT_OP_TYPES.CREATE_COMMENT) {
    // Each end of the anchor is a gap of its own: one before the span and
    // one after it leave the span inside the comment, unchanged.
    const { anchor } = edit;
    if (anchor.kind === "point") {
      const at = pastSpan(anchor.at, mapping);
      return at === undefined
        ? undefined
        : { ...edit, anchor: { ...anchor, at } };
    }
    const from = pastSpan(anchor.from, mapping);
    const to = pastSpan(anchor.to, mapping);
    return from === undefined || to === undefined
      ? undefined
      : { ...edit, anchor: { ...anchor, from, to } };
  }
  if ("at" in edit) {
    const at = pastSpan(edit.at, mapping);
    return at === undefined ? undefined : { ...edit, at };
  }
  if (reaches(edit.from, edit.to, span)) return undefined;
  const from = pastSpan(edit.from, mapping);
  const to = pastSpan(edit.to, mapping);
  return from === undefined || to === undefined
    ? undefined
    : { ...edit, from, to };
};

/** A paragraph a restoration rewrites: what it expects and what it gives. */
type Rewrite = {
  story: OpStory;
  blockId: string;
  expected: readonly ParagraphContent[];
  content: readonly ParagraphContent[];
};

/** The cut owner identifies every record that actually crosses a gap. */
const identitiesAcross = (
  content: readonly ParagraphContent[],
  gap: Gap,
): readonly string[] =>
  spanningRecords(content, [gap], 0, 1).flatMap((record) =>
    identitySlots(record).map(slotKey),
  );

/** Restoring content must keep edits at its span's edges on the same side of an identified record. */
const restorationMapping = ({ expected, content }: Rewrite): RestoreMapping => {
  const span = restoredSpan(expected, content);
  const kept = (source: Gap, target: Gap): boolean =>
    structurallyEqual(
      identitiesAcross(expected, source),
      identitiesAcross(content, target),
    );
  if (compareGaps(span.from, span.to) !== 0)
    return {
      span,
      emptyGap: undefined,
      keptEdges: {
        from: kept(span.from, span.from),
        to: kept(span.to, span.restoredTo),
      },
    };
  const emptyGap = [span.from, span.restoredTo].find((candidate) =>
    kept(span.from, candidate),
  );
  return { span, emptyGap, keptEdges: { from: true, to: true } };
};

const rewriteOf = (op: DocumentOp, at: TextPosition): Rewrite | undefined => {
  if (op.type === DOCUMENT_OP_TYPES.REPLACE_INLINE)
    return oneParagraph(op, at)
      ? {
          story: op.story,
          blockId: op.blockId,
          expected: op.expected,
          content: op.content,
        }
      : undefined;
  if (op.type !== DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE) return undefined;
  const expected = op.expected.anchors.filter((anchor) =>
    oneParagraph(anchor, at),
  );
  const state = op.state.anchors.filter((anchor) => oneParagraph(anchor, at));
  const [before] = expected;
  const [after] = state;
  return before === undefined ||
    after === undefined ||
    expected.length !== 1 ||
    state.length !== 1
    ? undefined
    : {
        story: before.story,
        blockId: before.blockId,
        expected: before.content,
        content: after.content,
      };
};

const inMainStory = (edit: ParagraphEdit): ParagraphEdit => {
  const main = (position: TextPosition): TextPosition => ({
    ...position,
    story: OP_STORIES.MAIN,
  });
  if (edit.type === DOCUMENT_OP_TYPES.CREATE_COMMENT) {
    const { anchor } = edit;
    return anchor.kind === "point"
      ? { ...edit, anchor: { ...anchor, at: main(anchor.at) } }
      : {
          ...edit,
          anchor: { ...anchor, from: main(anchor.from), to: main(anchor.to) },
        };
  }
  return "at" in edit
    ? { ...edit, at: main(edit.at) }
    : { ...edit, from: main(edit.from), to: main(edit.to) };
};

/**
 * A paragraph's content after an edit, applied to that paragraph alone: the
 * edit reads nothing outside its paragraph, wherever the paragraph is.
 */
type EditedContentResult =
  | { readonly ok: true; readonly content: readonly ParagraphContent[] }
  | {
      readonly ok: false;
      readonly reason: DocumentOpRefusalReason | undefined;
      readonly message: string;
    };

const editedContent = (
  edit: ParagraphEdit,
  blockId: string,
  content: readonly ParagraphContent[],
): EditedContentResult => {
  const document: Document = {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: {
        content: [
          { type: "paragraph", paraId: blockId, content: [...content] },
        ],
      },
    },
  };
  const applied = applyDocumentOps(document, [inMainStory(edit)]);
  if (applied.isErr())
    return {
      ok: false,
      reason: applied.error.reason,
      message: applied.error.message,
    };
  const updated = storyParagraphs(
    storyBody(applied.value.document, OP_STORIES.MAIN),
  ).find(({ paragraph }) => paragraph.paraId === blockId)?.paragraph.content;
  return updated === undefined
    ? {
        ok: false,
        reason: undefined,
        message: "The edit removed the paragraph.",
      }
    : { ok: true, content: updated };
};

const withRewrite = (
  op: DocumentOp,
  rewrite: Rewrite,
  expected: readonly ParagraphContent[],
  content: readonly ParagraphContent[],
): DocumentOp => {
  if (op.type === DOCUMENT_OP_TYPES.REPLACE_INLINE)
    return { ...op, expected, content };
  if (op.type !== DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE) return op;
  const replaced = (
    anchors: typeof op.expected.anchors,
    paragraph: readonly ParagraphContent[],
  ) =>
    anchors.map((anchor) =>
      oneParagraph(anchor, rewrite)
        ? { ...anchor, content: paragraph }
        : anchor,
    );
  return {
    ...op,
    expected: {
      ...op.expected,
      anchors: replaced(op.expected.anchors, expected),
    },
    state: { ...op.state, anchors: replaced(op.state.anchors, content) },
  };
};

/**
 * An insertion inside the span of a restoration that changes only the
 * records around its leaves, as taking a suggested deletion back does: the
 * same text stands on both sides of the point in both contents, so it keeps
 * its place where each takes it.
 */
const insideSameLeaves = (
  edit: ParagraphEdit,
  { blockId, expected, content }: Rewrite,
): ParagraphEdit | undefined =>
  edit.type === DOCUMENT_OP_TYPES.INSERT_CONTENT &&
  sameLeaves(units(expected), units(content)) &&
  editedContent(edit, blockId, expected).ok &&
  editedContent(edit, blockId, content).ok
    ? edit
    : undefined;

const spanConflict = (op: DocumentOp, over: DocumentOp) =>
  Result.err(
    new BatchRejection({
      reason: BATCH_REJECTION_REASONS.BLOCK_CONFLICT,
      message: "A concurrent edit reached the content a restoration changes.",
      opType: op.type,
      overType: over.type,
    }),
  );

/**
 * A restoration and a positional edit of one of its paragraphs: refused
 * when the edit reaches into the span (an insertion passes where only records
 * change there), or does not apply to the paragraph
 * alone (the refusal names why). Undefined for every other pair, which the
 * block footprint decides.
 */
export const transformRestorePair = (
  op: DocumentOp,
  over: DocumentOp,
): Result<readonly DocumentOp[], BatchRejection> | undefined => {
  const overEdit = paragraphEdit(over);
  const opEdit = paragraphEdit(op);
  const edit = overEdit ?? opEdit;
  if (edit === undefined) return undefined;
  const restoration = overEdit === undefined ? over : op;
  const rewrite = rewriteOf(restoration, editedParagraph(edit));
  if (rewrite === undefined)
    return restoration.type === DOCUMENT_OP_TYPES.REPLACE_INLINE ||
      restoration.type === DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE
      ? Result.err(
          new BatchRejection({
            reason: BATCH_REJECTION_REASONS.BLOCK_CONFLICT,
            message:
              "A restored paragraph does not take a concurrent edit alone: the restoration states no content for it.",
            opType: op.type,
            overType: over.type,
          }),
        )
      : undefined;
  const moved =
    editPast(edit, restorationMapping(rewrite)) ??
    insideSameLeaves(edit, rewrite);
  if (moved === undefined) return spanConflict(op, over);
  // An edit rebased over a restoration moves past its span.
  if (opEdit !== undefined && overEdit === undefined) return Result.ok([moved]);
  // A restoration rebased over an edit states what the edit leaves.
  const { blockId } = editedParagraph(edit);
  const expected = editedContent(edit, blockId, rewrite.expected);
  const content = editedContent(moved, blockId, rewrite.content);
  for (const result of [expected, content])
    if (!result.ok) {
      const needsNewIds =
        result.reason === DOCUMENT_OP_REFUSAL_REASONS.NEEDS_NEW_IDS;
      return Result.err(
        new BatchRejection({
          reason: needsNewIds
            ? BATCH_REJECTION_REASONS.INVALID_OPERATION
            : BATCH_REJECTION_REASONS.BLOCK_CONFLICT,
          message: needsNewIds
            ? result.message
            : `A restored paragraph does not take a concurrent edit alone: ${result.message}`,
          opType: op.type,
          overType: over.type,
        }),
      );
    }
  if (!expected.ok || !content.ok) return undefined;
  return Result.ok([
    withRewrite(op, rewrite, expected.content, content.content),
  ]);
};
