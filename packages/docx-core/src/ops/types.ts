/**
 * Document operations: text, formatting and review edits on
 * independently addressed document stories, direct or tracked.
 *
 * An operation names everything it needs. Positions are `(story, blockId,
 * offset)`, where `blockId` is the paragraph's `w14:paraId` and `offset` counts
 * the paragraph's logical units (see `offsets.ts`). Ids a new record takes are
 * carried in the operation (`splitBlock.newBlockId`), so applying one never
 * mints an identifier, reads a clock or draws a random number: equal inputs
 * give equal outputs wherever the operation runs.
 *
 * Every operation's inverse is an operation of the same schema, addressed the
 * same way. Supported text and review operations rebase their inverses over
 * concurrent edits; table operations decode as block-scoped edits, with
 * conflicting structural edits of the same table refused during transformation. An inverse states what it expects to find (the slice it
 * removes, the values a patch replaced, the fields of a paragraph it merges
 * away) and is refused as stale when that has changed.
 *
 * Wire format. Author operations enter JSON through {@link toOpEnvelope} or
 * `captureDocumentOp`, which record own undefined property presence. Applied
 * inverses already carry this metadata. The envelope names the schema. Operations embed model records (`Paragraph`,
 * `ParagraphContent`, property sets) as they stand in this schema version, so
 * those record shapes are part of the wire format too: changing one changes
 * what a journaled operation means, and needs a new schema version and a
 * migration of the journaled operations.
 */

import { INSERTION_SEAM_POLICIES } from "../model/content";
import type {
  BlockContent,
  Comment,
  DocumentBody,
  DocumentSettings,
  Endnote,
  Footnote,
  HeaderFooter,
  HeaderFooterType,
  Image,
  Paragraph,
  ParagraphContent,
  ParagraphFormatting,
  ParagraphMarkChange,
  ParagraphMarkPropertyChange,
  ParagraphPropertyChange,
  RecordField,
  SdtProperties,
  Section,
  SectionProperties,
  Table,
  TableCellFormatting,
  TableFormatting,
  TableRow,
  TableRowFormatting,
  TextFormatting,
  TrackedChangeInfo,
} from "../model/document";
import type {
  AbstractNumbering,
  NumberingDefinitions,
  NumberingInstance,
} from "../model/lists";
import type {
  CopiedPackagePart,
  MediaFile,
  Relationship,
  StyleDefinitions,
} from "../model/styles";
import { captureDocumentOp } from "./wire";

/** JSON-safe map presence, including an explicitly undefined section map. */
export type SectionMapState =
  | { type: "omitted" }
  | { type: "undefined" }
  | {
      type: "entries";
      value: readonly (readonly [HeaderFooterType, HeaderFooter])[];
    };

/** Section content is derived from the body's canonical blocks. */
export type SectionViewEntry = {
  properties: SectionProperties;
  headers: SectionMapState;
  footers: SectionMapState;
};

/** Exact presence and metadata of the derived section view. */
export type SectionViewState =
  | { type: "omitted" }
  | { type: "undefined" }
  | { type: "sections"; value: readonly SectionViewEntry[] };

type SectionViewChange = {
  expected: readonly SectionViewEntry[];
  restore: readonly SectionViewEntry[];
};

/**
 * The operation schema this module reads and writes.
 *
 * Version 21 addresses cell formatting by a nonempty list of cell patches.
 * Version 20 adds `setDrawing`, which sets the editable image of one drawing,
 * inline or anchored, addressed by its unit in a paragraph.
 * Version 19 adds `setCustomXmlMarkup`, which wraps blocks in a custom XML
 * element, takes an element's tags away or sets its own tracked records.
 * Version 18 adds `comments` and `newCommentIds` to `insertContent`: a
 * pasted copy of a standing comment's anchors takes a fresh comment id and a
 * copy of the thread the paste carries, or is left out without one.
 * Version 17 adds the `containerStart` insertion point: paragraphs or a table
 * before the first block of a block list, whatever kind that block is.
 * Version 16 adds `createdSince` to `restoreCommentState`: a restoration
 * rebased over concurrent comment creations keeps them.
 * Version 15 adds paragraph insertion beside tables and exact empty block
 * replacements. Older envelopes receive an unsupportedSchema refusal; old
 * operation payloads retain their meaning, with no automatic schema rewrite.
 * Version 14 restores section-view topology in story lifecycle inverses.
 * Older envelopes receive an unsupportedSchema refusal.
 * Version 12 adds `setContentControl`, which sets a block-level content
 * control's properties by its id.
 * Version 11 records, as a sequenced format's effect, the run a direct
 * format cut (`setRunProps` effect).
 * Version 9 adds exact, JSON-safe package resource replacement for clipboard imports.
 * Version 8 adds semantic table edits and exact whole-table restoration.
 * Version 7 adds lossless own-undefined operation snapshot presence and
 * explicit revision-boundary provenance. An explicit undefined patch value now
 * sets an own undefined field; null removes it and an absent key is untouched.
 * Older envelopes receive a structured
 * unsupportedSchema refusal; no older deployed journal clients are supported.
 * Version 6 extends PR6 schema 5 with numbering-instance creation, section-endpoint
 * edits and JSON-safe exact section-map/view presence. Older envelopes receive an
 * unsupportedSchema refusal; no older deployed journal clients are supported.
 * Version 5 adds explicit section-boundary removal/restoration and separately
 * rejectable paragraph-property reviews over an existing revision.
 * Version 5 adds header/footer/note story addresses and exact lifecycle operations.
 * Version 4 adds paragraph deletion through `deleteBlocks`, direct and tracked
 * whole-table operations with their exact structural inverse, terminal insertion,
 * and cell-ending paragraph marks on tracked row operations.
 * Version 3 added paragraph insertion through `insertBlocks` and the table-row
 * operations `insertRow`, `deleteRow` and `setTableRows`.
 * Version 2 added tracked changes: the `revision` stamp on the text, formatting
 * and paragraph operations, and the review operations `setParagraphReview`,
 * `replaceInline` and `resolveRevision`.
 */
export const DOCUMENT_OP_SCHEMA_VERSION = 21;

/**
 * The main story has a fixed address; other editable parts use their stable
 * relationship id or note id. Comment bodies are not yet editable stories.
 */
export const OP_STORIES: Readonly<{
  readonly MAIN: "main";
}> = Object.freeze({ MAIN: "main" } as const);

/** The stable identity of an independently editable package story. */
export type HeaderFooterStory = { kind: "header" | "footer"; rId: string };
export type NoteStory = { kind: "footnote" | "endnote"; id: number };
export type OpStory = typeof OP_STORIES.MAIN | HeaderFooterStory | NoteStory;

/**
 * A point in one paragraph's logical offset space.
 *
 * Several zero-width children (range markers, captured markup that shows
 * nothing, empty containers) can sit at one offset. `zeroWidthBefore` says how
 * many of them, in document order, come before the point; each operation
 * states what it assumes when the field is absent. It is a second coordinate
 * of the position: a step that rebases an operation over one that inserted or
 * removed zero-width children at the same offset shifts it as it shifts
 * `offset` over inserted or removed units.
 */
export type TextPosition = {
  story: OpStory;
  /** The paragraph's `w14:paraId`. */
  blockId: string;
  /** Logical units from the start of the paragraph, `0` to its length. */
  offset: number;
  zeroWidthBefore?: number;
};

/**
 * Per-key change: a value, including explicit undefined, sets an owned key;
 * null removes the key, and an omitted key is untouched.
 */
export type FormattingPatch<Formatting> = {
  readonly [Key in keyof Formatting]?: Formatting[Key] | null | undefined;
};

/** A change to a run property set (`w:rPr`). */
export type RunPropsPatch = FormattingPatch<TextFormatting>;

/** A change to a paragraph property set (`w:pPr`). */
export type ParagraphPropsPatch = FormattingPatch<ParagraphFormatting>;

/**
 * What a property set a patch leaves without keys becomes: absent, or an
 * empty set. The two state the same thing; the choice is how an inverse
 * gives back a record in the spelling it had.
 */
export const EMPTY_PROPERTY_SETS: Readonly<{
  readonly OMIT: "omit";
  readonly KEEP: "keep";
}> = Object.freeze({
  OMIT: "omit",
  KEEP: "keep",
} as const);

/** One of {@link EMPTY_PROPERTY_SETS}. */
export type EmptyPropertySet =
  (typeof EMPTY_PROPERTY_SETS)[keyof typeof EMPTY_PROPERTY_SETS];

/**
 * Inserted text takes the properties of the run it joins: the run holding the
 * unit before the position, or the one after it at the start of a paragraph.
 */
export const INHERIT_RUN_PROPS = "inherit";

/** The run properties inserted text carries. */
export type InsertedRunProps = typeof INHERIT_RUN_PROPS | TextFormatting;

/**
 * Paragraph content with its cut ends marked.
 *
 * `openStart` counts the levels of the first item's left edge that continue
 * content before the insertion point: `0` puts the items in as they are, `1`
 * merges the first item with the one ending at the point, `2` also merges
 * their first and last children, and so on. `openEnd` is the same for the
 * last item and the content after the point. It is the shape a deletion
 * removes, and the shape that puts it back.
 */
export type InlineSlice = {
  content: readonly ParagraphContent[];
  openStart: number;
  openEnd: number;
};

/**
 * Revision and content-control ids an operation gives the records it creates
 * by cutting an identified record in two (see `identity.ts`), each space's
 * taken in document order. The half holding the start keeps the record's id.
 */
export type NewIds = {
  /** For tracked changes and tracked property changes (`w:id`). */
  revision?: readonly number[];
  /** For content controls (`w:sdtPr/w:id`). */
  control?: readonly number[];
};

/**
 * Who made a tracked change and when, and the revision id (`w:id`) of the
 * first record the change creates.
 *
 * An operation carrying a stamp records its edit as a tracked change instead
 * of making it: the stamp's id names the first record the edit creates and
 * `newIds.revision` names the others, in document order. The id must be unused
 * in the package. A new tracked wrapper that would sit next to one with the
 * same author, date, initials and suggestion merges into it and creates no record, so an
 * author's burst of typing reads as one change.
 */
export type RevisionStamp = {
  id: number;
  author: string;
  /** `w:date`, as the author's client stated it. */
  date: string;
  initials?: string;
  /**
   * The pending suggestion the records belong to. A record of one suggestion
   * never merges into a record of another, or into an ordinary tracked change.
   */
  suggestionId?: string;
};

/** The paragraph fields a split gives the new paragraph, besides its id, content and mark. */
export type SplitParagraphFields = Omit<
  Paragraph,
  "type" | "paraId" | "content" | "sectionProperties" | "pPrMark"
>;

/** Explicit structural and review policies for editor intent compilation. */
export const SECTION_BOUNDARY_POLICIES: Readonly<{
  readonly REMOVE: "remove";
  readonly REPLACE: "replace";
}> = Object.freeze({
  REMOVE: "remove",
  REPLACE: "replace",
} as const);

/** The operation kinds of schema version 10. */
export const DOCUMENT_OP_TYPES: Readonly<{
  readonly CREATE_COMMENT: "createComment";
  readonly UPDATE_COMMENT_CONTENT: "updateCommentContent";
  readonly SET_COMMENT_RESOLUTION: "setCommentResolution";
  readonly DELETE_COMMENT: "deleteComment";
  readonly RESTORE_COMMENT_STATE: "restoreCommentState";
  readonly CREATE_HEADER_FOOTER: "createHeaderFooter";
  readonly REMOVE_HEADER_FOOTER: "removeHeaderFooter";
  readonly ADD_NOTE: "addNote";
  readonly REMOVE_NOTE: "removeNote";
  readonly SET_SECTION_PROPS: "setSectionProps";
  readonly RESTORE_STORY_PARTS: "restoreStoryParts";
  readonly DELETE_BLOCKS: "deleteBlocks";
  readonly INSERT_BLOCKS: "insertBlocks";
  readonly INSERT_TEXT: "insertText";
  readonly INSERT_CONTENT: "insertContent";
  readonly DELETE_RANGE: "deleteRange";
  readonly SPLIT_INLINE: "splitInline";
  readonly JOIN_INLINE: "joinInline";
  readonly SET_RUN_PROPS: "setRunProps";
  readonly SET_PARAGRAPH_PROPS: "setParagraphProps";
  readonly SPLIT_BLOCK: "splitBlock";
  readonly JOIN_BLOCKS: "joinBlocks";
  readonly REPLACE_BLOCKS: "replaceBlocks";
  readonly SET_PARAGRAPH_REVIEW: "setParagraphReview";
  readonly REPLACE_INLINE: "replaceInline";
  readonly RESOLVE_REVISION: "resolveRevision";
  readonly SET_REVISION_INFO: "setRevisionInfo";
  readonly INSERT_TABLE: "insertTable";
  readonly DELETE_TABLE: "deleteTable";
  readonly SET_CONTAINER_BLOCKS: "setContainerBlocks";
  readonly INSERT_ROW: "insertRow";
  readonly DELETE_ROW: "deleteRow";
  readonly SET_TABLE_ROWS: "setTableRows";
  readonly INSERT_COLUMN: "insertColumn";
  readonly DELETE_COLUMN: "deleteColumn";
  readonly MERGE_CELLS: "mergeCells";
  readonly SPLIT_CELL: "splitCell";
  readonly SET_TABLE_GRID: "setTableGrid";
  readonly SET_CELL_PROPS: "setCellProps";
  readonly SET_ROW_PROPS: "setRowProps";
  readonly SET_TABLE_PROPS: "setTableProps";
  readonly SET_TABLE: "setTable";
  readonly CREATE_NUMBERING_INSTANCE: "createNumberingInstance";
  readonly DELETE_NUMBERING_INSTANCE: "deleteNumberingInstance";
  readonly SET_SECTION_ENDPOINT: "setSectionEndpoint";
  readonly SET_PACKAGE_RESOURCES: "setPackageResources";
  readonly SET_CONTENT_CONTROL: "setContentControl";
  readonly SET_DRAWING: "setDrawing";
  readonly SET_CUSTOM_XML_MARKUP: "setCustomXmlMarkup";
}> = Object.freeze({
  CREATE_COMMENT: "createComment",
  UPDATE_COMMENT_CONTENT: "updateCommentContent",
  SET_COMMENT_RESOLUTION: "setCommentResolution",
  DELETE_COMMENT: "deleteComment",
  RESTORE_COMMENT_STATE: "restoreCommentState",
  CREATE_HEADER_FOOTER: "createHeaderFooter",
  REMOVE_HEADER_FOOTER: "removeHeaderFooter",
  ADD_NOTE: "addNote",
  REMOVE_NOTE: "removeNote",
  SET_SECTION_PROPS: "setSectionProps",
  RESTORE_STORY_PARTS: "restoreStoryParts",
  DELETE_BLOCKS: "deleteBlocks",
  INSERT_BLOCKS: "insertBlocks",
  INSERT_TEXT: "insertText",
  INSERT_CONTENT: "insertContent",
  DELETE_RANGE: "deleteRange",
  SPLIT_INLINE: "splitInline",
  JOIN_INLINE: "joinInline",
  SET_RUN_PROPS: "setRunProps",
  SET_PARAGRAPH_PROPS: "setParagraphProps",
  SPLIT_BLOCK: "splitBlock",
  JOIN_BLOCKS: "joinBlocks",
  REPLACE_BLOCKS: "replaceBlocks",
  SET_PARAGRAPH_REVIEW: "setParagraphReview",
  REPLACE_INLINE: "replaceInline",
  RESOLVE_REVISION: "resolveRevision",
  SET_REVISION_INFO: "setRevisionInfo",
  INSERT_TABLE: "insertTable",
  DELETE_TABLE: "deleteTable",
  SET_CONTAINER_BLOCKS: "setContainerBlocks",
  INSERT_ROW: "insertRow",
  DELETE_ROW: "deleteRow",
  SET_TABLE_ROWS: "setTableRows",
  INSERT_COLUMN: "insertColumn",
  DELETE_COLUMN: "deleteColumn",
  MERGE_CELLS: "mergeCells",
  SPLIT_CELL: "splitCell",
  SET_TABLE_GRID: "setTableGrid",
  SET_CELL_PROPS: "setCellProps",
  SET_ROW_PROPS: "setRowProps",
  SET_TABLE_PROPS: "setTableProps",
  SET_TABLE: "setTable",
  CREATE_NUMBERING_INSTANCE: "createNumberingInstance",
  DELETE_NUMBERING_INSTANCE: "deleteNumberingInstance",
  SET_SECTION_ENDPOINT: "setSectionEndpoint",
  SET_PACKAGE_RESOURCES: "setPackageResources",
  SET_CONTENT_CONTROL: "setContentControl",
  SET_DRAWING: "setDrawing",
  SET_CUSTOM_XML_MARKUP: "setCustomXmlMarkup",
} as const);

/** One of {@link DOCUMENT_OP_TYPES}. */
export type DocumentOpType =
  (typeof DOCUMENT_OP_TYPES)[keyof typeof DOCUMENT_OP_TYPES];

/**
 * Insert text at a position.
 *
 * `runProps` is either {@link INHERIT_RUN_PROPS} or the exact property set the
 * text carries. When the set differs from the run at the position, the text
 * becomes a run of its own and that run is split around it; `newIds` names
 * the ids of the second half when the run carries some. The text goes in
 * exactly at the gap `at` names: after the zero-width leaves
 * `at.zeroWidthBefore` counts (all of them when it is absent) and before the
 * rest. It joins the run holding the leaf before that gap, else the one
 * holding the leaf after it, whatever kind of leaf either is.
 *
 * With `revision`, the text is a tracked insertion: it is wrapped in an
 * `Insertion` carrying the stamp, cutting the records around it down to a
 * level that admits one. Text landing inside another stamp's insertion or
 * move splits that record around it rather than nesting inside it.
 *
 * Inside tracked-removed content that no other run borders, the text is the
 * closed run an {@link InsertContentOp} would put there: it cuts the removed
 * record and stands between its pieces, tracked or not.
 */
export type InsertTextOp = {
  type: typeof DOCUMENT_OP_TYPES.INSERT_TEXT;
  at: TextPosition;
  /** Characters only: tabs, breaks and other inline atoms are not text. */
  text: string;
  runProps: InsertedRunProps;
  newIds?: NewIds;
  revision?: RevisionStamp;
};

/**
 * Insert paragraph content at a position: runs, fields, markers, anything a
 * paragraph holds.
 *
 * The content is cut in at the point, splitting the runs and containers the
 * point falls inside; the slice's open ends then merge with the halves. A
 * slice that would merge two records that were separate is refused.
 * Absent `zeroWidthBefore` puts the point before the first zero-width child
 * at the offset that opens a range, after the others, and outside a link,
 * content control or wrapper whose edge is there (`gapOf`, `insertion`).
 *
 * With `revision`, the inserted content is a tracked insertion, as for
 * {@link InsertTextOp}. It is refused where an open end would continue
 * tracked-removed content, and when it holds a comment boundary or
 * reference, which no tracked change can hold.
 *
 * A comment owns one range. A comment anchor of the slice whose kind its
 * comment already has standing in the document is a copy: when `comments`
 * carries that comment's thread and the slice holds the comment's range (or
 * point) whole, the thread's anchors take the ids `newCommentIds` lists and
 * the thread is copied under them; otherwise those anchors are left out. An
 * anchor completing a comment's range goes in as it is, a repeated one is
 * left out, and a carried thread none of whose anchors stand joins the
 * records unless they hold it. A thread it adds belongs to its suggestion.
 */
export type InsertContentOp = {
  type: typeof DOCUMENT_OP_TYPES.INSERT_CONTENT;
  at: TextPosition;
  slice: InlineSlice;
  seamPolicy?: typeof INSERTION_SEAM_POLICIES.MERGE_PLAIN_RUNS;
  newIds?: NewIds;
  revision?: RevisionStamp;
  /**
   * The comment threads the slice carries, as a paste copies them: each
   * root names, by its id, anchors of the slice; replies follow their root.
   * Their paragraphs need ids the package does not use.
   */
  comments?: readonly Comment[];
  /**
   * Fresh comment ids for the carried threads a paste copies, one per
   * comment of each copied thread, in carried order. Unused ones are left.
   */
  newCommentIds?: readonly number[];
};

/**
 * Remove what lies between two positions of one paragraph: its units and the
 * zero-width children strictly inside. Absent `zeroWidthBefore` keeps the
 * zero-width children at both ends. A run or container left with nothing is
 * removed; one the range passes through keeps its two ends as one record.
 *
 * `join` then merges the records meeting where the range was, that many
 * levels below the ones running across it, as {@link JoinInlineOp} does: the
 * inverse of an insertion that cut records is one deletion.
 *
 * `expected` is the slice the deletion must remove, compared without the
 * fields a relayout recomputes. It is how an inverse refuses to apply to
 * content that has changed since.
 *
 * With `revision`, the deletion is tracked and removes nothing. Content
 * already inside a deletion or moved away is left as it is; content inside an
 * insertion or a move gets a deletion nested inside that record; everything
 * else is wrapped in a `Deletion` carrying the stamp, an inline content
 * control the range covers whole going in with its content. A record the
 * range covers whole goes in with the comment anchors it holds, and accepting
 * the deletion removes them, as the direct deletion does. A range holding a
 * bare comment boundary or reference is refused, since no tracked change
 * takes one in; `planTrackedDeletion` plans the deletions around them. A
 * tracked deletion joins nothing, so `join` must be absent.
 */
export type DeleteRangeOp = {
  type: typeof DOCUMENT_OP_TYPES.DELETE_RANGE;
  from: TextPosition;
  to: TextPosition;
  /** Comment anchors this range owns even when their partners stand outside it. */
  deletesCommentAnchors?: readonly number[];
  join?: number;
  expected?: InlineSlice;
  newIds?: NewIds;
  revision?: RevisionStamp;
};

/**
 * Cut the innermost `depth` records that run across a position in two,
 * leaving the ones around them whole. Absent `zeroWidthBefore` is `0`.
 */
export type SplitInlineOp = {
  type: typeof DOCUMENT_OP_TYPES.SPLIT_INLINE;
  at: TextPosition;
  depth: number;
  newIds?: NewIds;
};

/**
 * Merge the records meeting at a position, `depth` levels below the ones that
 * already run across it. Merged records must be alike in everything but
 * their content and ids; the first's ids stand for both. Absent
 * `zeroWidthBefore` is `0`.
 *
 * With `ifAlike`, the join is the seam of an edit rather than a record it
 * restores: records that are not alike, that carry ids the merge would
 * retire, or that a run already runs across, and a position where no
 * records meet are left as they are, and the operation changes nothing. Typing joins its run to alike runs this
 * way, so the join still applies, or keeps out, where a concurrent edit has
 * changed the records beside it.
 *
 * With `yields`, a rebase added the seam to an insertion it moved over a
 * paragraph join. Its author never asked for it, so rebasing it refuses no
 * edit: a concurrent edit passes it, and it goes when its place does.
 */
export type JoinInlineOp = {
  type: typeof DOCUMENT_OP_TYPES.JOIN_INLINE;
  at: TextPosition;
  depth: number;
  ifAlike?: true;
  yields?: true;
};

/** Whether a tracked run patch appends an independently rejectable review. */
export const PROPERTY_REVIEW_POLICIES: Readonly<{
  readonly APPEND: "append";
}> = Object.freeze({
  APPEND: "append",
} as const);

/**
 * Patch the run properties of every run between two positions of one
 * paragraph, splitting runs at the range ends. A run the patch does not change
 * is kept whole. Absent `zeroWidthBefore` keeps zero-width children at both
 * ends out of the range.
 *
 * `expected` states the values the patched keys must have on every run in the
 * range (`null` for absent) and refuses the patch as stale otherwise.
 * `joinStart` and `joinEnd` merge the runs meeting at the range ends that many
 * levels once the patch is applied, as {@link JoinInlineOp} does; the inverse
 * of a patch that cut runs uses them.
 *
 * Under `propertyReview: "append"`, a run patched back to the formatting its
 * pending change started from keeps no pending change.
 *
 * With `revision`, every run the patch changes records a tracked property
 * change (`w:rPrChange`) whose previous formatting is the run's own property
 * set before the patch. A run already carrying one keeps it, and with it the
 * formatting it started from. A tracked patch joins nothing, so `joinStart`
 * and `joinEnd` must be absent.
 * `propertyReview: "append"` coalesces an editor action into one pending review.
 * It retains the first baseline and records the latest formatter's metadata.
 * A suggestion's patch of a run whose pending change is not that suggestion's
 * is refused: rejecting the suggestion would discard the other change too.
 */
export type SetRunPropsOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_RUN_PROPS;
  from: TextPosition;
  to: TextPosition;
  patch: RunPropsPatch;
  whenEmpty?: EmptyPropertySet;
  expected?: RunPropsPatch;
  joinStart?: number;
  joinEnd?: number;
  newIds?: NewIds;
  revision?: RevisionStamp;
  propertyReview?: typeof PROPERTY_REVIEW_POLICIES.APPEND;
};

/**
 * Patch a paragraph's own property set. `expected` states the values the
 * patched keys must have (`null` for absent) and refuses the patch as stale
 * otherwise.
 *
 * With `revision`, the paragraph records a tracked property change
 * (`w:pPrChange`) whose previous formatting is its own property set before
 * the patch, or folds into the one it already carries: its original baseline and
 * id stay, and its author/date become the latest stamp. A patch also records
 * changed mark properties as `w:pPr/w:rPr/w:rPrChange`. When both records
 * are new, `newIds` supplies a distinct id for the mark properties.
 */
export type SetParagraphPropsOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS;
  story: OpStory;
  blockId: string;
  patch: ParagraphPropsPatch;
  whenEmpty?: EmptyPropertySet;
  expected?: ParagraphPropsPatch;
} & (
  | { revision?: undefined; newIds?: never }
  | { revision: RevisionStamp; newIds?: NewIds }
);

/**
 * Paragraph formatting that belongs to the paragraph mark's run properties
 * (`w:pPr/w:rPr`) rather than to the paragraph properties a `w:pPrChange`
 * records.
 */
export const PARAGRAPH_MARK_FORMATTING_KEYS: readonly [
  "runProperties",
  "runInWithNext",
] = Object.freeze([
  "runProperties",
  "runInWithNext",
] as const satisfies readonly (keyof ParagraphFormatting)[]);

/** Which half of a split, or of a join, a rule applies to. */
export const SPLIT_HALVES: Readonly<{
  readonly FIRST: "first";
  readonly SECOND: "second";
}> = Object.freeze({
  FIRST: "first",
  SECOND: "second",
} as const);

/** One of {@link SPLIT_HALVES}. */
export type SplitHalf = (typeof SPLIT_HALVES)[keyof typeof SPLIT_HALVES];

/**
 * Split a paragraph in two at a position.
 *
 * One half keeps the paragraph's identity and own fields (`paraId`, `textId`,
 * unmodelled attributes, properties); the other is a new paragraph named
 * `newBlockId`, taking the fields in `newParagraph`, or a copy of the
 * paragraph's properties when the operation states none. `newHalf` says which
 * half is new: by default the second when the position ends the paragraph
 * (a paragraph added after it), else the first (the text before the position
 * moves to a paragraph of its own, and the paragraph continues with the rest).
 * The paragraph mark always ends the second half, so the section break, the
 * mark's tracked change and the pending property changes go with it; when the
 * second half is the new one, `newParagraph` states no property changes.
 * `firstMark` is the tracked change of the mark the split creates, which ends
 * the first half. Absent `zeroWidthBefore` stands where an insertion does
 * (see {@link InsertContentOp}).
 *
 * A split inside a tracked change, a content control or a run with a tracked
 * property change continues it in the second half as a record of its own:
 * `newIds` names its ids, outermost record first.
 *
 * With `revision`, the mark the split creates is a tracked insertion
 * (`firstMark` must then be absent), and the new paragraph, when its paragraph
 * properties differ from the source's and it carries no property change,
 * records one from the source's. Rejecting the mark removes it, which leaves
 * the second half with the first's content before its own. A property change
 * does not record the mark's run properties, so a new second half, which ends
 * with the paragraph's own mark, must state the same ones as the paragraph.
 */
export type SplitBlockOp = {
  type: typeof DOCUMENT_OP_TYPES.SPLIT_BLOCK;
  at: TextPosition;
  /** `w14:paraId` of the new paragraph: eight hex digits, unused in the document. */
  newBlockId: string;
  newHalf?: SplitHalf;
  newParagraph?: SplitParagraphFields;
  firstMark?: ParagraphMarkChange;
  /** Exact inverse restoration of a removed section boundary on the first half. */
  firstSectionProperties?: SectionProperties;
  sectionView?: SectionViewChange;
  newIds?: NewIds;
  revision?: RevisionStamp;
};

/**
 * Join a paragraph with the paragraph that directly follows it in the same
 * container. The joined paragraph has the first's paragraph properties, or
 * the second's when the first holds no content, and the second's mark: its
 * run properties, section break, tracked change and the pending property
 * changes. It keeps the identity and own fields of the
 * `survivor` half, by default the second, and the other's id is retired.
 * An absent or zero `depth` merges the two plain runs at the seam when the
 * parser would merge them. A positive `depth` merges that many levels of the
 * records meeting at the join, as {@link JoinInlineOp} does.
 *
 * `expectedRetired` states the own fields of the paragraph the join retires,
 * and `expectedSurvivor` the review fields of the one it keeps, which the
 * join replaces; either refuses the join as stale when it differs (fields a
 * relayout recomputes are not compared).
 *
 * With `revision`, the join is tracked and moves nothing: the first
 * paragraph's mark becomes a tracked deletion, refused when the mark already
 * carries a tracked change, and the second takes the paragraph properties
 * the direct join would give it as a tracked property change. Accepting removes the mark, which
 * leaves the second paragraph with the first's content before its own: what
 * the direct join leaves. A tracked join always leaves the second, so
 * `survivor` must then be absent or `second`. A `depth` is recorded on the
 * deleted mark, and accepting merges the records at the seam to that depth
 * as the direct join does.
 */
export type JoinBlocksOp = {
  type: typeof DOCUMENT_OP_TYPES.JOIN_BLOCKS;
  story: OpStory;
  blockId: string;
  nextBlockId: string;
  depth?: number;
  survivor?: SplitHalf;
  expectedRetired?: SplitParagraphFields;
  expectedSurvivor?: ParagraphReviewFields;
  /** Explicitly remove the first paragraph's section boundary with its mark. */
  sectionBoundary?: typeof SECTION_BOUNDARY_POLICIES.REMOVE;
  sectionView?: SectionViewChange;
  newIds?: NewIds;
  revision?: RevisionStamp;
};

/** A paragraph-relative insertion point in one block list. */
export type BlockInsertionPoint =
  { type: "before"; blockId: string } | { type: "after"; blockId: string };

/**
 * Insert paragraphs beside an existing paragraph or table, or at the start of
 * a block list, with pre-minted ids. A table is addressed by a paragraph of
 * its own, and a list by a paragraph it holds, as in TableInsertionPoint.
 * Tracked table-side insertion refuses an earlier pending first-paragraph
 * source owner in the same containing block list.
 * Section-bearing paragraphs are refused. With `revision`, each inserted
 * paragraph receives an inserted mark and its content an insertion wrapper.
 * A tracked insertion after a paragraph no paragraph follows marks the
 * anchor's mark as the inserted one and gives the last new paragraph the
 * anchor's former mark. Each paragraph has one break marker and one property
 * history, so a new mark cannot overwrite pending break history.
 * Imported inline records keep their own review and content-control ids.
 */
export type InsertBlocksOp = {
  type: typeof DOCUMENT_OP_TYPES.INSERT_BLOCKS;
  story: OpStory;
  at: TableInsertionPoint;
  blocks: readonly Paragraph[];
  revision?: RevisionStamp;
  /** With `revision`, the insertion is the destination of a move: `w:moveTo`. */
  move?: true;
  newIds?: NewIds;
};

/**
 * Delete adjacent paragraphs in one block list. A following paragraph keeps
 * its identity and fields. At the end of a block list, the last selected
 * paragraph survives: it takes the preceding paragraph's content and
 * paragraph properties when present, keeping its own mark properties and id;
 * without a preceding paragraph it becomes empty.
 *
 * With `revision`, selected content is wrapped in deletions and the removed
 * breaks are marked. The container-final paragraph never receives a mark.
 * Section boundaries, non-paragraph following blocks and conflicting
 * paragraph reviews are refused rather than partially removed. Tracked deletion
 * of content carrying revision or content-control ids is also unsupported.
 */
export type DeleteBlocksOp = {
  type: typeof DOCUMENT_OP_TYPES.DELETE_BLOCKS;
  story: OpStory;
  blockIds: readonly string[];
  revision?: RevisionStamp;
  /** With `revision`, the deletion is the source of a move: `w:moveFrom`. */
  move?: true;
  newIds?: NewIds;
};

/**
 * Replace a run of adjacent paragraphs with other paragraphs, or remove it.
 * An empty replacement must preserve the containing story/cell invariants;
 * its inverse inserts the captured paragraphs at a surviving boundary or
 * restores the enclosing block list exactly. An empty replacement cannot
 * remove a captured container-final mark.
 *
 * `expected` is the paragraphs as they stand: they are found by `paraId` and
 * compared structurally (without the fields a relayout recomputes), so a
 * replacement authored against another state is refused rather than applied
 * over it. An inverse leaves out the paragraphs beside the change that the
 * operation did not change.
 */
export type ReplaceBlocksOp = {
  type: typeof DOCUMENT_OP_TYPES.REPLACE_BLOCKS;
  story: OpStory;
  expected: readonly Paragraph[];
  blocks: readonly Paragraph[];
  /** Exact structural replacement may intentionally change section boundaries. */
  sectionBoundaries?: typeof SECTION_BOUNDARY_POLICIES.REPLACE;
  sectionView?: SectionViewChange;
};

/**
 * A paragraph's review fields: its paragraph properties, their tracked change
 * and its mark's tracked change. An absent field is absent on the paragraph.
 */
export type ParagraphReviewFields = {
  formatting?: ParagraphFormatting;
  propertyChanges?: ParagraphPropertyChange[];
  markPropertyChange?: ParagraphMarkPropertyChange;
  pPrMark?: ParagraphMarkChange;
};

/**
 * Set a paragraph's review fields exactly. `expected` is what they are now,
 * and `review` what they become; the inverse swaps the two. A new mark on a
 * paragraph that ends its story is refused: there is no next paragraph to join
 * it with. One that ends a table cell takes an inserted or deleted mark, which
 * a tracked row gives its cells.
 */
export type SetParagraphReviewOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW;
  story: OpStory;
  blockId: string;
  expected: ParagraphReviewFields;
  review: ParagraphReviewFields;
  /**
   * The stamp of the records `review` adds, so they are reported as the
   * revisions the operation made, as a suggestion's other records are.
   */
  revision?: RevisionStamp;
};

/**
 * Replace a paragraph's whole content. `expected` is the content as it
 * stands, compared structurally; the inverse swaps it with `content`. Ids the
 * new content carries must be unused elsewhere in the package.
 */
export type ReplaceInlineOp = {
  type: typeof DOCUMENT_OP_TYPES.REPLACE_INLINE;
  story: OpStory;
  blockId: string;
  expected: readonly ParagraphContent[];
  content: readonly ParagraphContent[];
};

/** What resolving a tracked change does with it. */
export const REVISION_DECISIONS: Readonly<{
  readonly ACCEPT: "accept";
  readonly REJECT: "reject";
}> = Object.freeze({
  ACCEPT: "accept",
  REJECT: "reject",
} as const);

/** One of {@link REVISION_DECISIONS}. */
export type RevisionDecision =
  (typeof REVISION_DECISIONS)[keyof typeof REVISION_DECISIONS];

/**
 * Accept or reject tracked changes by revision id: insertions, deletions and
 * moves, run and paragraph property changes, paragraph marks, and row insertions
 * and deletions.
 *
 * - Accepting an insertion or rejecting a deletion keeps the content and
 *   drops the wrapper; the other two remove the content, changes nested in it
 *   included. A tracked change left with nothing in it goes.
 * - Accepting a property change drops the record; rejecting one restores the
 *   formatting it recorded.
 * - Accepting an inserted mark or rejecting a deleted one keeps the break and
 *   drops the record. The other two remove the mark, and the paragraph's
 *   properties go with it: the next paragraph is left, with its id,
 *   properties, mark and pending property changes, and the first's content
 *   before its own. The result does not depend on the order marks are
 *   resolved in. A mark with no next paragraph to join (a
 *   table follows, or the paragraph ends its container) loses its record,
 *   unless the paragraph holds no content and goes with it: removing a
 *   paragraph is a block operation, so that is refused (`untrackable`), as is
 *   a join at a section break.
 * - Row insertions and deletions are resolved after inline changes and before
 *   paragraph marks. Keeping a row clears its structural revision; removing
 *   it also removes its nested revisions. Removing every row removes the
 *   table, preserving the surrounding paragraphs.
 * - Records the resolution leaves meeting are merged as far as they are
 *   alike: the pieces a change cut apart are one record again.
 *
 * It is applied as the primitive operations it expands to, atomically, and
 * its inverse is theirs. Ids no record carries are skipped, so resolving the
 * same ids again changes nothing.
 */
export type ResolveRevisionOp = {
  type: typeof DOCUMENT_OP_TYPES.RESOLVE_REVISION;
  story: OpStory;
  revisionIds: readonly number[];
  decision: RevisionDecision;
};

/**
 * Rewrite the metadata of the revisions with these ids, keeping their content
 * and their ids: every record carrying an id takes the info given for it.
 * Adopting a pending suggestion as ordinary tracked changes is this, with the
 * suggestion id dropped and the adopter's attribution. Its inverse writes the
 * previous metadata back.
 */
export type SetRevisionInfoOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_REVISION_INFO;
  story: OpStory;
  infos: readonly TrackedChangeInfo[];
};

/**
 * Insert a row at a zero-based index in the table holding `blockId`.
 * The paragraph reference selects the innermost table containing it.
 * With `revision`, the row, its cell content and
 * cell-ending paragraph marks record insertion. `newIds` supplies the
 * additional physical revision ids.
 */
export type InsertRowOp = {
  type: typeof DOCUMENT_OP_TYPES.INSERT_ROW;
  story: OpStory;
  blockId: string;
  at: number;
  row: TableRow;
  revision?: RevisionStamp;
  newIds?: NewIds;
};

/**
 * Remove the row holding `blockId`, or record a row and cell-content deletion
 * with `revision`. The innermost containing row is selected. `expected`, when
 * present, refuses a stale row. Direct removal of the last row removes its
 * table; tracked deletion keeps a row not pending deletion.
 */
export type DeleteRowOp = {
  type: typeof DOCUMENT_OP_TYPES.DELETE_ROW;
  story: OpStory;
  blockId: string;
  expected?: TableRow;
  revision?: RevisionStamp;
  newIds?: NewIds;
};

/**
 * Replace a table's rows exactly, with a structural staleness precondition.
 * This is the inverse and resolution primitive for row operations. An empty
 * row list removes the table, with an exact structural inverse.
 */
export type SetTableRowsOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_TABLE_ROWS;
  story: OpStory;
  blockId: string;
  expected: readonly TableRow[];
  rows: readonly TableRow[];
};

/** Whether the package numbering part was omitted, explicitly undefined, or present. */
export type NumberingPartState =
  | { type: "omitted" }
  | { type: "undefined" }
  | { type: "definitions"; value: NumberingDefinitions };

/** Add a pre-allocated numbering instance and optional abstract definition. */
export type CreateNumberingInstanceOp = {
  type: typeof DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE;
  num: NumberingInstance;
  abstractNum?: AbstractNumbering;
  expected?: NumberingPartState;
  restore?: NumberingPartState;
};

/** Remove the exact instance created by the paired operation. */
export type DeleteNumberingInstanceOp = {
  type: typeof DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE;
  num: NumberingInstance;
  abstractNum?: AbstractNumbering;
  expected?: NumberingPartState;
  restore?: NumberingPartState;
};

/** Presence is explicit so inverses restore omitted and undefined package fields exactly. */
export type PackageResourcePart<Value> =
  | { type: "omitted" }
  | { type: "undefined" }
  | { type: "present"; value: Value };

/** JSON-safe media bytes, rather than an ArrayBuffer that JSON discards. */
export type PackageResourceMedia = Omit<MediaFile, "data"> & {
  data: readonly number[];
};

/** A copied part's bytes, JSON-safe as media's are. */
export type PackageResourceCopiedPart = Omit<CopiedPackagePart, "data"> & {
  data: readonly number[];
};

/** Package definitions captured before and after an explicit clipboard import. */
export type PackageResources = {
  styles: PackageResourcePart<StyleDefinitions>;
  numbering: PackageResourcePart<NumberingDefinitions>;
};

export type PackageResourcePresence = PackageResourcePart<unknown>["type"];

export type PackageResourceEntry<Value> =
  { type: "absent" } | { type: "present"; value: Value };

export type PackageResourceEntryChange<Value> = {
  key: string;
  expected: PackageResourceEntry<Value>;
  next: PackageResourceEntry<Value>;
};

/** Keyed changes to a package map; entries the operation leaves alone are not carried. */
export type PackageResourceMapChange<Value> = {
  expected: PackageResourcePresence;
  next: PackageResourcePresence;
  entries: readonly PackageResourceEntryChange<Value>[];
};

/**
 * Set one content control's properties exactly: its value (`w:lastValue`,
 * `w14:checked`, `w:fullDate`), placeholder state and binding. The control is
 * addressed by its `w:sdtPr/w:id`, block-level or inline, in one story.
 * `expected` is what its properties are now and `properties` what they become;
 * the inverse swaps the two. The control's id and type do not change, and its
 * content is edited by the text operations. `blockIds` names the paragraphs
 * the control holds (block-level) or sits in (inline), in document order: the
 * blocks a concurrent change conflicts with.
 */
export type SetContentControlOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL;
  story: OpStory;
  controlId: number;
  blockIds: readonly string[];
  expected: SdtProperties;
  properties: SdtProperties;
};

/**
 * Set the editable image of one drawing: its size, wrap, position, transform,
 * anchor attributes, names, alt text, title or outline. `at` is the drawing's
 * unit in its paragraph, so an inline and an anchored drawing are addressed
 * alike. `expected` is the image as it stands and `image` what it becomes;
 * the inverse swaps the two. The image keeps its media and identity fields
 * (`IMAGE_MEDIA_FIELDS`), and a drawing written back from its raw XML alone
 * is refused.
 */
export type SetDrawingOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_DRAWING;
  at: TextPosition;
  expected: Image;
  image: Image;
};

/** Replace merged definitions and change keyed package entries, refusing stale package data. */
export type SetPackageResourcesOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES;
  expected: PackageResources;
  resources: PackageResources;
  relationships: PackageResourceMapChange<Relationship>;
  media: PackageResourceMapChange<PackageResourceMedia>;
  /** Carried only when the operation changes the copied parts. */
  copiedParts?: PackageResourceMapChange<PackageResourceCopiedPart>;
  /**
   * Carried only when the operation changes a note, comment, header or
   * footer part's relationships: each entry is one part's relationships,
   * whole.
   */
  annotationRelationships?: PackageResourceMapChange<readonly Relationship[]>;
};

/** A section endpoint is either a paragraph's sectPr or the body's final sectPr. */
export type SectionEndpoint =
  { type: "paragraph"; blockId: string } | { type: "final" };
export type SectionPropertiesState =
  | { type: "omitted" }
  | { type: "undefined" }
  | { type: "present"; value: SectionProperties };
export type SetSectionEndpointOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT;
  endpoint: SectionEndpoint;
  expected?: SectionPropertiesState;
  properties: SectionPropertiesState;
  expectedSectionMetadata?: SectionViewState;
  sectionMetadata?: SectionViewState;
};

/**
 * Where a table goes: beside a paragraph, or beside the innermost table
 * holding the paragraph `blockId` names, in the block list holding that
 * table, touching it, where no paragraph stands on that side to name; or,
 * with `containerStart`, before the first block of the block list (a story,
 * cell, note, text box or block content control) that holds the paragraph
 * `blockId` names directly, whatever kind that first block is: the one place
 * no paragraph or table names when the list starts with a block that holds
 * no paragraph, such as an empty content control. Every container ends with
 * a paragraph, so one is always there to name the list by.
 */
export type TableInsertionPoint =
  | BlockInsertionPoint
  | { type: "beforeTable"; blockId: string }
  | { type: "afterTable"; blockId: string }
  | { type: "containerStart"; blockId: string };

/**
 * Insert a table before or after a paragraph, or beside a table. Tracking
 * records each row, cell content and cell-ending paragraph mark. At a
 * container's end, `terminal` moves the source content into a new preceding
 * paragraph while retaining the source id and fields on the untracked final
 * paragraph.
 */
export type InsertTableOp = {
  type: typeof DOCUMENT_OP_TYPES.INSERT_TABLE;
  story: OpStory;
  at: TableInsertionPoint;
  table: Table;
  revision?: RevisionStamp;
  newIds?: NewIds;
  terminal?: { beforeBlockId: string };
};

/**
 * Remove the innermost table holding the addressed paragraph. Its block list
 * must retain a paragraph for the inverse. Tracking records row, cell-content
 * and cell-ending paragraph-mark deletions without removing content.
 */
export type DeleteTableOp = {
  type: typeof DOCUMENT_OP_TYPES.DELETE_TABLE;
  story: OpStory;
  blockId: string;
  expected?: Table;
  revision?: RevisionStamp;
  newIds?: NewIds;
};

/**
 * Exact structural inverse for table edits. The addressed paragraph stays in
 * the edited list or a descendant. Unrelated edits in that list make it stale.
 * Section boundaries are preserved; a mark on the paragraph that ends a story
 * or cell is exact model data, including after independent row resolution.
 */
export type SetContainerBlocksOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS;
  story: OpStory;
  blockId: string;
  /** Number of enclosing lists between the anchor and the target list. */
  ancestorDepth?: number;
  expected: readonly BlockContent[];
  blocks: readonly BlockContent[];
};

/**
 * Change the tags of the custom XML elements in one block list and nothing
 * they wrap: wrap blocks in an element, take an element's tags away leaving
 * its content, or set an element's own tracked records (`insertion`,
 * `deletion`, written as ranges around it). The list is the one holding the
 * paragraph `blockId`, `ancestorDepth` lists out, as for
 * {@link SetContainerBlocksOp}; `expected` is that list now and `blocks` what
 * it becomes. With every element's tags taken away the two read the same,
 * so no content changes. The inverse swaps the two.
 */
export type SetCustomXmlMarkupOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_CUSTOM_XML_MARKUP;
  story: OpStory;
  blockId: string;
  /** Number of enclosing lists between the paragraph and the target list. */
  ancestorDepth?: number;
  expected: readonly BlockContent[];
  blocks: readonly BlockContent[];
  /**
   * The stamp of the records `blocks` adds, so they are reported as the
   * revisions the operation made, as a suggestion's other records are.
   */
  revision?: RevisionStamp;
};

/** Create a deterministically identified part and bind it to one section variant. */
export type CreateHeaderFooterOp = {
  type: typeof DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER;
  sectionIndex: number;
  story: HeaderFooterStory;
  referenceType: HeaderFooterType;
  content: BlockContent[];
};
export type RemoveHeaderFooterOp = {
  type: typeof DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER;
  sectionIndex: number;
  story: HeaderFooterStory;
  referenceType: HeaderFooterType;
};
export type AddNoteOp = {
  type: typeof DOCUMENT_OP_TYPES.ADD_NOTE;
  at: TextPosition;
  note: Footnote | Endnote;
  revision?: RevisionStamp;
  newIds?: NewIds;
};
export type RemoveNoteOp = {
  type: typeof DOCUMENT_OP_TYPES.REMOVE_NOTE;
  at: TextPosition;
  story: NoteStory;
  revision?: RevisionStamp;
  newIds?: NewIds;
};
export type SetSectionPropsOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_SECTION_PROPS;
  sectionIndex: number;
  patch: FormattingPatch<SectionProperties>;
};
// These layout-only switches are read from the seed document. Story edits do
// not own them and existing journals have no slots for them.
export const STORY_UNOWNED_SETTINGS: readonly [
  "noExtraLineSpacing",
  "suppressTopSpacing",
] = Object.freeze([
  "noExtraLineSpacing",
  "suppressTopSpacing",
] as const satisfies readonly (keyof DocumentSettings)[]);

/** JSON-safe lifecycle deltas: omitted fields are unowned, null restores absence. */
type StoryPartFields = {
  /** Owned fields whose source explicitly had an undefined own property. */
  undefinedFields?: readonly (
    | {
        target: "body";
        keys: readonly (keyof NonNullable<StoryParts["body"]>)[];
      }
    | {
        target: "package";
        keys: readonly (keyof Omit<
          StoryParts,
          "body" | "sections" | "sectionView" | "undefinedFields"
        >)[];
      }
    | {
        target: "section";
        index: number;
        keys: readonly (keyof Omit<
          NonNullable<StoryParts["sections"]>[number],
          "index"
        >)[];
      }
  )[];
  body?: {
    [
      Key in Exclude<RecordField<DocumentBody>, "sections">
    ]?: Key extends "content"
      ? DocumentBody[Key]
      : Exclude<DocumentBody[Key], undefined> | null;
  };
  headers?: readonly (readonly [string, HeaderFooter])[] | null;
  footers?: readonly (readonly [string, HeaderFooter])[] | null;
  footnotes?: readonly Footnote[] | null;
  endnotes?: readonly Endnote[] | null;
  settings?: Omit<
    DocumentSettings,
    (typeof STORY_UNOWNED_SETTINGS)[number]
  > | null;
};
/** Section contents stay derived; a complete view and narrow metadata never overlap. */
export type StoryParts = StoryPartFields &
  (
    | {
        sectionView?: never;
        sections?: readonly {
          index: number;
          properties?: Section["properties"];
          headers?:
            readonly (readonly [HeaderFooterType, HeaderFooter])[] | null;
          footers?:
            readonly (readonly [HeaderFooterType, HeaderFooter])[] | null;
        }[];
      }
    | { sectionView: SectionViewState; sections?: never }
  );
/** Exact stale-checked lifecycle inverse; unrelated package parts stay untouched. */
export type RestoreStoryPartsOp = {
  type: typeof DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS;
  expected: StoryParts;
  parts: StoryParts;
};

/** A paragraph selects its innermost table; columns are logical grid slots. */
type TableEditTarget = {
  story: OpStory;
  blockId: string;
  revision?: RevisionStamp;
  newIds?: NewIds;
};

/**
 * Insert `count` adjacent columns (one when absent), each `width` wide,
 * before column (including the final boundary); fresh ids are in reading
 * order, row by row. Tracked, the columns share one grid change.
 */
export type InsertColumnOp = TableEditTarget & {
  type: typeof DOCUMENT_OP_TYPES.INSERT_COLUMN;
  column: number;
  width: number;
  count?: number;
  newBlockIds: readonly string[];
};
/** Remove adjacent columns together, with one column when count is absent. */
export type DeleteColumnOp = TableEditTarget & {
  type: typeof DOCUMENT_OP_TYPES.DELETE_COLUMN;
  column: number;
  count?: number;
};
/** Half-open logical rectangle; every touched span must be wholly contained. */
export type MergeCellsOp = TableEditTarget & {
  type: typeof DOCUMENT_OP_TYPES.MERGE_CELLS;
  top: number;
  bottom: number;
  left: number;
  right: number;
  newBlockIds: readonly string[];
};
/** Split the addressed span into unit cells; the top-left cell keeps its content and identity. */
export type SplitCellOp = TableEditTarget & {
  type: typeof DOCUMENT_OP_TYPES.SPLIT_CELL;
  newBlockIds: readonly string[];
};
/**
 * Resize the existing logical grid without changing its topology. No widths
 * leaves the grid unmeasured, for a table laid out from its contents.
 */
export type SetTableGridOp = TableEditTarget & {
  type: typeof DOCUMENT_OP_TYPES.SET_TABLE_GRID;
  columnWidths: readonly number[];
};
export type CellPatch = {
  blockId: string;
  patch: FormattingPatch<TableCellFormatting>;
};
/** Distinct cells of one physical table, in revision allocation order. */
export type SetCellPropsOp = Omit<TableEditTarget, "blockId"> & {
  type: typeof DOCUMENT_OP_TYPES.SET_CELL_PROPS;
  cells: readonly [CellPatch, ...CellPatch[]];
};
export type SetRowPropsOp = TableEditTarget & {
  type: typeof DOCUMENT_OP_TYPES.SET_ROW_PROPS;
  patch: FormattingPatch<TableRowFormatting>;
};
export type SetTablePropsOp = TableEditTarget & {
  type: typeof DOCUMENT_OP_TYPES.SET_TABLE_PROPS;
  patch: FormattingPatch<TableFormatting>;
};
/** Exact inverse/resolution primitive, including grid and captured markup. */
export type SetTableOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_TABLE;
  story: OpStory;
  blockId: string;
  expected: Table;
  table: Table;
};
export type TableEditOp =
  | InsertColumnOp
  | DeleteColumnOp
  | MergeCellsOp
  | SplitCellOp
  | SetTableGridOp
  | SetCellPropsOp
  | SetRowPropsOp
  | SetTablePropsOp;

/** Table intent ids are derived from topology by the shared compiler. */
export type TableIntentOperation = {
  [Kind in TableEditOp["type"]]: Omit<
    Extract<TableEditOp, { type: Kind }>,
    "revision" | "newIds" | "newBlockIds"
  >;
}[TableEditOp["type"]];

/** A comment definition owns one range, point, thread relation or revision association. */
export type CommentAnchor =
  | { kind: "range"; from: TextPosition; to: TextPosition }
  | { kind: "point"; at: TextPosition }
  | { kind: "reply"; parentId: number }
  | { kind: "revision"; story: OpStory; revisionId: number };
export type CreateCommentOp = {
  type: typeof DOCUMENT_OP_TYPES.CREATE_COMMENT;
  comment: Omit<Comment, "parentId">;
  anchor: CommentAnchor;
  newIds?: NewIds;
};
export type UpdateCommentContentOp = {
  type: typeof DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT;
  id: number;
  content: readonly Paragraph[];
  /** `suggestionId: null` adopts a proposed comment as an ordinary one. */
  patch?: FormattingPatch<
    Pick<Comment, "author" | "initials" | "date" | "suggestionId">
  >;
};
export type SetCommentResolutionOp = {
  type: typeof DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION;
  id: number;
  status: "open" | "resolved";
};
export type DeleteCommentOp = {
  type: typeof DOCUMENT_OP_TYPES.DELETE_COMMENT;
  id: number;
  scope: "thread" | "reply";
};
/**
 * A comment range marker standing between blocks rather than in a paragraph,
 * addressed by the nearest block of its own block list that holds a
 * paragraph: the nearest such block after it, or before it when none follows.
 */
export type CommentBoundaryAnchor = {
  story: OpStory;
  /** That block's first paragraph after the marker, or its last before it. */
  blockId: string;
  /** How many block lists that paragraph's own list lies below the marker's. */
  depth: number;
  /** Whether the marker stands before or after that block. */
  side: "before" | "after";
  /** How many blocks, other markers of the same comments aside, stand between the two. */
  gap: number;
  node: Extract<
    BlockContent,
    { type: "commentRangeStart" } | { type: "commentRangeEnd" }
  >;
};
/** Exact owned comment records and the paragraph fragments containing their anchors. */
export type CommentState = {
  relationshipPresence: "absent" | "undefined" | "present";
  relationships: readonly {
    index: number;
    key: string;
    relationship: Relationship;
  }[];
  listPresence: "absent" | "undefined" | "present";
  records: readonly { index: number; comment: Comment }[];
  anchors: readonly {
    story: OpStory;
    blockId: string;
    content: readonly ParagraphContent[];
  }[];
  /**
   * The owned markers standing between blocks, in document order; absent
   * when there are none. Each one's addressing paragraph is also one of
   * `anchors`, so an edit to it conflicts with the restoration.
   */
  boundaries?: readonly CommentBoundaryAnchor[];
};
export type RestoreCommentStateOp = {
  type: typeof DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE;
  ids: readonly number[];
  /** Only identities introduced or retired by anchor scaffolding cuts. */
  scaffoldIds: NewIds;
  expected: CommentState;
  state: CommentState;
  /**
   * Comments created concurrently since the restoration was captured, in the
   * order they were created: it applies as if they were absent, then each
   * takes its place again before the first comment with a greater id, as its
   * creation does. Absent when there are none.
   */
  createdSince?: readonly number[];
};

export type CommentOp =
  | CreateCommentOp
  | UpdateCommentContentOp
  | SetCommentResolutionOp
  | DeleteCommentOp
  | RestoreCommentStateOp;

/** A schema-version-10 document operation. */
export type DocumentOp = (
  | CommentOp
  | CreateHeaderFooterOp
  | RemoveHeaderFooterOp
  | AddNoteOp
  | RemoveNoteOp
  | SetSectionPropsOp
  | RestoreStoryPartsOp
  | DeleteBlocksOp
  | InsertTableOp
  | DeleteTableOp
  | SetContainerBlocksOp
  | InsertBlocksOp
  | InsertTextOp
  | InsertContentOp
  | DeleteRangeOp
  | SplitInlineOp
  | JoinInlineOp
  | SetRunPropsOp
  | SetParagraphPropsOp
  | SplitBlockOp
  | JoinBlocksOp
  | ReplaceBlocksOp
  | SetParagraphReviewOp
  | ReplaceInlineOp
  | ResolveRevisionOp
  | SetRevisionInfoOp
  | InsertRowOp
  | DeleteRowOp
  | SetTableRowsOp
  | TableEditOp
  | SetTableOp
  | CreateNumberingInstanceOp
  | DeleteNumberingInstanceOp
  | SetSectionEndpointOp
  | SetPackageResourcesOp
  | SetContentControlOp
  | SetDrawingOp
  | SetCustomXmlMarkupOp
) & {
  /** Own undefined fields recorded by the operation capture boundary. */
  undefinedFields?: readonly (readonly string[])[];
};

/**
 * An operation as it is journaled and sent: the schema that reads it, and the
 * operation. A reader refuses an envelope of a schema it does not know rather
 * than guess what its fields mean.
 */
export type DocumentOpEnvelope = {
  schema: typeof DOCUMENT_OP_SCHEMA_VERSION;
  op: DocumentOp;
};

/** An operation in the envelope it is journaled and sent in. */
export const toOpEnvelope = (op: DocumentOp): DocumentOpEnvelope => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  op: captureDocumentOp(op),
});

/** The blocks an operation changed, by id. */
export type TouchedBlocks = {
  modified: readonly string[];
  inserted: readonly string[];
  removed: readonly string[];
  /**
   * Removed paragraphs whose content an edit joined into another paragraph,
   * each with the paragraph that holds it now. A join keeps the second
   * paragraph's id (a paragraph mark that goes leaves the one after it); a
   * host holding a removed id re-anchors on its survivor.
   */
  absorbed?: readonly ParagraphAbsorption[];
  /**
   * Tracked changes a resolution joined into the alike change they met, the
   * pieces of one change rejoining where what stood between them went, each
   * with the change that holds their content now and keeps its id. A host
   * holding an absorbed revision id decides the survivor instead.
   */
  absorbedRevisions?: readonly RevisionAbsorption[];
};

/** A tracked change a resolution joined into another, and the one it joined. */
export type RevisionAbsorption = {
  /** The id no record carries any more. */
  absorbed: number;
  /** The id of the change that holds its content now. */
  survivor: number;
};

/** A paragraph an edit joined into another, and the paragraph it joined. */
export type ParagraphAbsorption = {
  /** The removed paragraph's id. */
  absorbed: string;
  /** The id of the paragraph that holds its content now. */
  survivor: string;
};
