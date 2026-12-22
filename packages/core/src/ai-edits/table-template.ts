/**
 * Building a table from another document's table rather than from a grid of
 * strings.
 *
 * `insertTable` and `insertTableRow` describe their content as cell texts,
 * which is the right shape for a caller that writes a table from nothing. A
 * comparison is not that caller: the table it adds already exists in the
 * document it is comparing against, complete with its `w:tblPr`, its
 * `w:tblGrid` widths, per-row `w:trPr`, per-cell `w:tcPr` — spans, vertical
 * merges, shading, borders, margins, alignment — and cell paragraphs carrying
 * their own properties. Rebuilding that from text loses every one of them, and
 * a consumer accepting the redline then gets a table that is not the one it
 * was compared to.
 *
 * So the operation may be handed the node it should place. The copy is
 * structural and keeps everything by default; what it cannot bring is what
 * only the package it came from can resolve — a relationship id (a drawing, a
 * hyperlink), a note or comment id, a bookmark, a paragraph identity, or a
 * tracked change belonging to the other document's history. Everything that
 * describes the table itself travels.
 */

import {
  Fragment,
  type Mark,
  type Node as PMNode,
  type Schema,
} from "prosemirror-model";

import { tableFormattingForNewRecord } from "@stll/docx-core/model";

import {
  cloneTableCellsWithParagraphPropertyCaptures,
  decodeTableCellParagraphSourcePayload,
  proseParagraphAttrsWithoutPropertySource,
  recreateProseNodeWithDetachedParagraphPropertySource,
} from "../docx/paragraphPropertySource";
import {
  expectHyperlinkMarkAttrs,
  expectTableCellAttrs,
} from "../prosemirror/attrs";
import { RUN_FORMATTING_MARK_NAMES } from "../prosemirror/runFormattingMarkNames";
import type { TrackedChangeProvenance } from "../prosemirror/schema/marks";
import type { TableCellFormatting } from "../types/formatting";
import { stripBlockIdentityAttrs } from "./block-identity";

/** The node an operation should place, by the id of the operation placing it. */
export type FolioTableTemplates = ReadonlyMap<string, PMNode>;

/**
 * Nodes that name something the other package owns: a drawing's relationship,
 * an anchored frame's, a bookmark's, comment's or move's id, inside a
 * paragraph or standing between a cell's blocks. They resolve to nothing once
 * the table has crossed, so they are dropped rather than copied into a
 * dangling reference: a comment reference whose comment the receiving package
 * lacks cannot be recorded as inserted, and a marker after a cell's last
 * paragraph leaves the cell no final paragraph to carry the row's mark.
 */
const PACKAGE_BOUND_NODE_NAMES: ReadonlySet<string> = new Set([
  "image",
  "textBox",
  "textBoxAnchor",
  "shape",
  "bookmarkBoundary",
  "blockBookmarkBoundary",
  "commentReference",
  "commentRangeBoundary",
  "blockCommentRangeBoundary",
  "moveRangeBoundary",
  "blockMoveRangeBoundary",
]);

/**
 * Marks that name something the other package owns. Run properties are the
 * point of copying the runs at all, so the denial is narrow: a relationship, a
 * note, a comment, and the other document's revisions.
 */
const PACKAGE_BOUND_MARK_NAMES: ReadonlySet<string> = new Set([
  "hyperlink",
  "footnoteRef",
  "comment",
  "insertion",
  "deletion",
  "runPropertyChange",
]);

/**
 * What crossing into another package carries. `strict` carries nothing
 * package-bound. `comparison-story` is a header or footer a comparison
 * recreates in the base: it rebinds the external links, and its inline atom
 * match restores each embedded picture with a relationship of the part.
 */
type CrossPackageMode = "strict" | "comparison-story";

/** Package-bound nodes a comparison story carries across: see {@link CrossPackageMode}. */
const COMPARISON_STORY_NODE_NAMES: ReadonlySet<string> = new Set(["image"]);

const canRebindExternalHyperlink = (mark: Mark): boolean => {
  if (mark.type.name !== "hyperlink") return false;
  const { href, rId } = expectHyperlinkMarkAttrs(mark);
  const hasRelationshipId = typeof rId === "string" && rId.length > 0;
  return (
    (href.length > 0 && !href.startsWith("#")) ||
    (href.length === 0 && !hasRelationshipId)
  );
};

/**
 * Paragraph attrs cleared on a copied paragraph: its identity, the bookmarks
 * and empty hyperlinks that name package-scoped ids, the section it ended, and
 * the tracked-change history of the document it came from. Its formatting —
 * style, alignment, spacing, indentation, borders, shading, tabs — is what the
 * copy exists to carry, and stays.
 */
const CLEARED_PARAGRAPH_ATTRS = [
  "bookmarks",
  "_emptyHyperlinks",
  "_propertyChanges",
  "pPrMark",
  "_suggestedInsert",
  "_sectionProperties",
  "renderedPageBreakBefore",
] as const;

/** Table, row and cell attrs that record the other document's revisions. */
const CLEARED_TABLE_ATTRS = ["tblPrChange", "_suggestedInsert"] as const;
const CLEARED_ROW_ATTRS = [
  "trIns",
  "trDel",
  "trPrChange",
  "tblPrExChange",
] as const;
const CLEARED_CELL_ATTRS = ["cellMarker", "tcPrChange"] as const;

const hasAuthoredValue = (value: unknown): boolean => {
  if (
    value === null ||
    value === undefined ||
    value === false ||
    value === ""
  ) {
    return false;
  }
  return !Array.isArray(value) || value.length > 0;
};

const clearedAttrsOf = (node: PMNode): readonly string[] => {
  switch (node.type.spec["tableRole"]) {
    case "table":
      return CLEARED_TABLE_ATTRS;
    case "row":
      return CLEARED_ROW_ATTRS;
    case "cell":
    case "header_cell":
      return CLEARED_CELL_ATTRS;
    default:
      return node.isTextblock ? CLEARED_PARAGRAPH_ATTRS : [];
  }
};

const losesAuthoredAttrs = (node: PMNode): boolean =>
  clearedAttrsOf(node).some((name) => hasAuthoredValue(node.attrs[name]));

/**
 * Whether a target table can cross into the base package without semantic
 * content being stripped from its template.
 *
 * Paragraph identities are deliberately excluded: they are regenerated in
 * the receiving document. Package-owned relationships, annotations,
 * bookmarks and unresolved revision metadata are not portable and therefore
 * make a replacement unsafe. Callers can retain their granular plan instead.
 */
export const tableTemplateCanCrossPackageLosslessly = (
  template: PMNode,
  mode: CrossPackageMode = "strict",
): boolean => {
  let portable = true;
  const inspect = (node: PMNode): boolean => {
    if (
      (PACKAGE_BOUND_NODE_NAMES.has(node.type.name) &&
        !(
          mode === "comparison-story" &&
          COMPARISON_STORY_NODE_NAMES.has(node.type.name)
        )) ||
      node.marks.some(
        (mark) =>
          PACKAGE_BOUND_MARK_NAMES.has(mark.type.name) &&
          !(mode === "comparison-story" && canRebindExternalHyperlink(mark)),
      ) ||
      losesAuthoredAttrs(node)
    ) {
      portable = false;
      return false;
    }
    return true;
  };
  if (!inspect(template)) {
    return false;
  }
  template.descendants(inspect);
  return portable;
};

const withoutAttrs = (
  attrs: Record<string, unknown>,
  cleared: readonly string[],
): Record<string, unknown> => {
  const next = { ...attrs };
  for (const key of cleared) {
    next[key] = null;
  }
  return next;
};

/**
 * A structural tracked change on a table row.
 *
 * A whole-table insertion has no element of its own in the format: every row
 * carries `w:trPr/w:ins`, and every run inside it carries `w:ins` as well. A
 * consumer that reads only run-level revisions keeps the text of a rejected
 * insertion when the row marker stands alone, so the two are always written
 * together.
 */
export type TableStructureRevision = {
  revisionId: number;
  author: string;
  date: string;
  /** Optional author initials (w:initials), carried for round-trip. */
  initials?: string;
  /**
   * `"suggested"` marks the produced `trIns`/`trDel`/`cellMarker` as an AI
   * proposal that is stripped from serialized DOCX until accepted.
   */
  provenance?: TrackedChangeProvenance;
  suggestionId?: string;
};

type TemplateContext = {
  /** Present when the copy is an insertion; absent when it only supplies shape. */
  revision: TableStructureRevision | null;
  insertion: Mark | null;
  /**
   * Clamp a vertical merge on the copied row's own cells. A cell that merged
   * downwards in the document it came from reached rows that are not the
   * receiving table's.
   */
  clampRowSpan: boolean;
};

const insertionMarkOf = (
  schema: Schema,
  revision: TableStructureRevision | null,
): Mark | null => {
  const markType = schema.marks["insertion"];
  if (!revision || !markType) {
    return null;
  }
  const { revisionId, author, date, initials, provenance, suggestionId } =
    revision;
  return markType.create({
    revisionId,
    author,
    date,
    ...(initials !== undefined && { initials }),
    ...(provenance !== undefined && { provenance }),
    ...(suggestionId !== undefined && { suggestionId }),
  });
};

const copiedAttrs = (
  node: PMNode,
  context: TemplateContext,
): Record<string, unknown> => {
  const sourceAttrs = node.isTextblock
    ? stripBlockIdentityAttrs(node.attrs)
    : node.attrs;
  const attrs = withoutAttrs(sourceAttrs, clearedAttrsOf(node));
  switch (node.type.spec["tableRole"]) {
    case "table":
      return attrs;
    case "row":
      return context.revision ? { ...attrs, trIns: context.revision } : attrs;
    case "cell":
    case "header_cell": {
      if (context.clampRowSpan) {
        return {
          ...attrs,
          rowspan: 1,
          _docxVMergeContinuationCells: null,
        };
      }
      const continuationCells =
        expectTableCellAttrs(node)._docxVMergeContinuationCells;
      return continuationCells !== undefined && continuationCells !== null
        ? {
            ...attrs,
            _docxVMergeContinuationCells:
              cloneTableCellsWithParagraphPropertyCaptures(
                decodeTableCellParagraphSourcePayload(continuationCells),
              ),
          }
        : attrs;
    }
    default:
      return attrs;
  }
};

/**
 * One node of the template, or `null` when it names something the package it
 * came from owns. Inline content carries the insertion mark; a nested table is
 * copied by the same rules as the one holding it.
 */
const copyNode = (node: PMNode, context: TemplateContext): PMNode | null => {
  if (PACKAGE_BOUND_NODE_NAMES.has(node.type.name)) {
    return null;
  }
  const marks = node.marks.filter(
    ({ type }) => !PACKAGE_BOUND_MARK_NAMES.has(type.name),
  );
  if (node.isLeaf) {
    // A revision belongs on the run, which is a leaf. Putting one on an inline
    // container as well would mark the same characters twice, and resolving
    // the revision would then delete the container's range and its children's.
    return node.mark(
      node.isInline && context.insertion
        ? [...marks, context.insertion]
        : marks,
    );
  }
  // A cell's rowspan is only clamped on the row being placed. A nested table's
  // rows are its own, and their merges reach rows that travel with them.
  const inner =
    node.type.spec["tableRole"] === "table"
      ? { ...context, clampRowSpan: false }
      : context;
  const content: PMNode[] = [];
  node.forEach((child) => {
    const copied = copyNode(child, inner);
    if (copied) {
      content.push(copied);
    }
  });
  return recreateProseNodeWithDetachedParagraphPropertySource(node, {
    attrs: copiedAttrs(node, context),
    content: Fragment.fromArray(content),
    marks,
  });
};

type TableFromTemplateOptions = {
  schema: Schema;
  template: PMNode;
  /** Present in tracked mode: the whole table is stamped as one insertion. */
  revision?: TableStructureRevision;
};

/**
 * The template table, ready to insert: its properties, grid, rows and cells
 * carried verbatim, nested tables included, and every row plus every run
 * stamped as an insertion when the caller is tracking changes.
 *
 * `null` when the template is not a table or holds no rows, so the caller can
 * fall back to the operation's own cell texts rather than place something that
 * is not one.
 */
export const tableFromTemplate = ({
  schema,
  template,
  revision,
}: TableFromTemplateOptions): PMNode | null => {
  if (
    template.type.spec["tableRole"] !== "table" ||
    template.childCount === 0
  ) {
    return null;
  }
  return copyNode(template, {
    revision: revision ?? null,
    insertion: insertionMarkOf(schema, revision ?? null),
    clampRowSpan: false,
  });
};

type TableRowFromTemplateOptions = {
  template: PMNode;
  /** Grid columns the row has to occupy, from the table receiving it. */
  columnCount: number;
};

/**
 * The template row, ready to insert into an existing table.
 *
 * Refused — `null`, so the caller falls back to the operation's cell texts —
 * when the row's cells do not span exactly the receiving table's grid: a row
 * of a different width would leave the table's map inconsistent with its own
 * grid. A cell that merged vertically in the document it came from is placed
 * unmerged, because the rows it reached into are not this table's.
 */
export const tableRowFromTemplate = ({
  template,
  columnCount,
}: TableRowFromTemplateOptions): PMNode | null => {
  if (template.type.spec["tableRole"] !== "row" || template.childCount === 0) {
    return null;
  }
  let spanned = 0;
  template.forEach((cell) => {
    const colspan: unknown = cell.attrs["colspan"];
    spanned += typeof colspan === "number" ? colspan : 1;
  });
  if (spanned !== columnCount) {
    return null;
  }
  // The caller stamps the row's own insertion and marks its runs, so the copy
  // carries neither.
  return copyNode(template, {
    revision: null,
    insertion: null,
    clampRowSpan: true,
  });
};

/**
 * Cell attrs a new cell does not take from the one beside it: its identity,
 * its revisions, the content controls and custom-XML wrappers around it (they
 * name elements of their own), and its merges, which reach rows and columns
 * the new cell is not part of.
 */
const NEIGHBOUR_ONLY_CELL_ATTRS = [
  ...CLEARED_CELL_ATTRS,
  "_docxCellId",
  "_omittedGridSlot",
  "contentControls",
  "carrierStack",
  "_preserveVMergeRestart",
  "_docxVMergeContinuationCells",
] as const;

/** Width attrs of a cell, which describe its whole span. */
const CELL_SPAN_WIDTH_ATTRS = ["width", "widthType", "_authoredWidth"] as const;

/**
 * The neighbour's `w:tcPr` as a new cell states it: without its merges, its
 * conditional-format flags (they record where the neighbour sits in the
 * table), the children no reader typed (a revision may be among them) and the
 * verbatim source, which would write all of those back.
 */
const neighbourCellFormatting = (
  formatting: TableCellFormatting | null | undefined,
  spansColumns: boolean,
): TableCellFormatting | null => {
  if (formatting === null || formatting === undefined) {
    return null;
  }
  const {
    gridSpan: _gridSpan,
    vMerge: _vMerge,
    conditionalFormat: _conditionalFormat,
    preserved: _preserved,
    width,
    ...rest
  } = tableFormattingForNewRecord(formatting);
  return spansColumns || width === undefined ? rest : { ...rest, width };
};

/**
 * Run marks a new run takes from its neighbour: its character formatting, not
 * a revision, comment, link or note it belongs to. Hidden text stays out, so
 * the new text is never invisible because the run beside it was.
 */
const neighbourRunMarks = (cell: PMNode): readonly Mark[] => {
  let marks: readonly Mark[] = [];
  let found = false;
  cell.descendants((node) => {
    if (found) return false;
    if (!node.isText) return true;
    found = true;
    marks = node.marks.filter(
      ({ type }) =>
        RUN_FORMATTING_MARK_NAMES.has(type.name) && type.name !== "hidden",
    );
    return false;
  });
  return marks;
};

export type TableCellShape = {
  /** An empty cell with the neighbour's cell and first-paragraph properties. */
  cell: PMNode;
  /** The character formatting of the neighbour's first run. */
  runMarks: readonly Mark[];
};

type TableCellShapeOptions = {
  /** The cell in the same column of the neighbouring row. */
  neighbour: PMNode;
  /**
   * The grid column, counted from the neighbour's first, the new cell sits
   * under. A neighbour spanning several columns gives each new cell its own.
   */
  columnOffset: number;
};

/**
 * A new cell shaped like the one beside it, for an inserted row: the
 * neighbour's `w:tcPr` (widths, borders, shading, margins, alignment),
 * its first paragraph's properties (style, spacing, justification,
 * numbering), and its first run's character formatting for the text that
 * goes in.
 *
 * `null` when the neighbour is not a cell the new one can take a look from —
 * an omitted grid slot — so the caller builds a plain cell instead.
 */
export const tableCellShapeFrom = ({
  neighbour,
  columnOffset,
}: TableCellShapeOptions): TableCellShape | null => {
  const role = neighbour.type.spec["tableRole"];
  if (role !== "cell" && role !== "header_cell") {
    return null;
  }
  const neighbourAttrs = expectTableCellAttrs(neighbour);
  if (neighbourAttrs._omittedGridSlot) {
    return null;
  }
  const spansColumns = neighbourAttrs.colspan > 1;
  const dropped: ReadonlySet<string> = new Set<string>([
    ...NEIGHBOUR_ONLY_CELL_ATTRS,
    ...(spansColumns ? CELL_SPAN_WIDTH_ATTRS : []),
  ]);
  const attrs: Record<string, unknown> = Object.fromEntries(
    Object.entries(neighbour.attrs).filter(([key]) => !dropped.has(key)),
  );
  const columnWidth = neighbourAttrs.colwidth?.[columnOffset];
  attrs["colspan"] = 1;
  attrs["rowspan"] = 1;
  attrs["colwidth"] = columnWidth === undefined ? null : [columnWidth];
  attrs["_originalFormatting"] = neighbourCellFormatting(
    neighbourAttrs._originalFormatting,
    spansColumns,
  );

  const firstParagraph = neighbour.firstChild;
  const paragraph = firstParagraph?.isTextblock
    ? firstParagraph.type.create(
        proseParagraphAttrsWithoutPropertySource(
          withoutAttrs(
            stripBlockIdentityAttrs(firstParagraph.attrs),
            CLEARED_PARAGRAPH_ATTRS,
          ),
        ),
      )
    : null;
  const cell =
    paragraph === null
      ? neighbour.type.createAndFill(attrs)
      : neighbour.type.createChecked(attrs, paragraph);
  return cell === null
    ? null
    : {
        cell,
        runMarks: paragraph === null ? [] : neighbourRunMarks(neighbour),
      };
};
