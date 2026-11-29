import { TaggedError, type TaggedErrorClass } from "better-result";

import type { FolioDocxConformanceIssue } from "../validateDocxConformance";

/** Why a template plan call stopped; every refusal names one of these. */
export const TEMPLATE_PLAN_ERROR_CODES: readonly [
  "archive-unreadable",
  "part-missing",
  "xml-unreadable",
  "plan-invalid",
  "sha-mismatch",
  "unknown-block",
  "hash-mismatch",
  "block-unplaced",
  "block-placed-twice",
  "strip-label-mismatch",
  "label-not-writable",
  "merge-invalid",
  "reference-span-invalid",
  "reference-target-unplaced",
  "highlight-span-invalid",
  "numbering-unknown",
  "style-unknown",
  "tracked-changes",
  "unsupported-content",
  "verification-failed",
] = Object.freeze([
  "archive-unreadable",
  "part-missing",
  "xml-unreadable",
  "plan-invalid",
  "sha-mismatch",
  "unknown-block",
  "hash-mismatch",
  "block-unplaced",
  "block-placed-twice",
  "strip-label-mismatch",
  "label-not-writable",
  "merge-invalid",
  "reference-span-invalid",
  "reference-target-unplaced",
  "highlight-span-invalid",
  "numbering-unknown",
  "style-unknown",
  "tracked-changes",
  "unsupported-content",
  "verification-failed",
] as const);

export type TemplatePlanErrorCode = (typeof TEMPLATE_PLAN_ERROR_CODES)[number];

const TemplatePlanErrorBase: TaggedErrorClass<"TemplatePlanError"> =
  TaggedError("TemplatePlanError");

/** A refused analysis, plan or output. `report` is set for `verification-failed`. */
export class TemplatePlanError extends TemplatePlanErrorBase<{
  message: string;
  code: TemplatePlanErrorCode;
  blockId?: string;
  part?: string;
  report?: TemplatePlanReport;
  cause?: unknown;
}> {}

export type DocxBlockNumbering = {
  numId: number;
  ilvl: number;
  abstractNumId: number;
  /**
   * The level prints a bullet: its label is a mark, whatever character
   * stands for it (a font's `o` as much as a dot), and no designator.
   */
  bullet?: true;
  /**
   * The text face a bullet's mark is a character of, when the level names
   * one: set in another face the mark is another shape, so a level that
   * prints it elsewhere needs the face too.
   */
  bulletFont?: string;
  /**
   * The level's text (`w:lvlText`): `%1.%2` prints the counters of the
   * first two levels. Absent where the level states none.
   */
  lvlText?: string;
  /** The format the level counts in (`w:numFmt`, `decimal` under legal
   *  numbering); stated with `lvlText`. */
  numFmt?: string;
  /** The level prints its counters in arabic numerals (`w:isLgl`). */
  legal?: true;
};

/**
 * A `REF` field of a paragraph (ECMA-376 Part 1, 17.16.5.52). Without a
 * number switch it shows the content of the bookmark it names; with one,
 * the number of the paragraph the bookmark stands in. A plan that places
 * the paragraph the bookmark marks can keep the field a field: a
 * `TemplatePlanReference` over its span to that paragraph, with its
 * switches and its result.
 */
export type DocxBlockCrossReference = {
  /** The span of the paragraph's `text` the field's result takes. */
  start: number;
  end: number;
  /** The field's code as the document states it, e.g. ` REF Annex3 \h `. */
  instruction: string;
  /** The bookmark the field names. */
  bookmark: string;
  /**
   * The paragraph of the main story the bookmark starts in, the one whose
   * number a number switch shows: where the bookmark ends there or further
   * on. Null when it ends in front of its start, stands between blocks, or
   * is not there.
   */
  targetBlockId: string | null;
  /**
   * Whether the bookmark holds all of that paragraph's content, so that a
   * field without a number switch shows the paragraph's text, which is
   * what a plan's own bookmark on the paragraph holds.
   */
  targetWhole: boolean;
};

export type DocxTableCell = {
  row: number;
  col: number;
  /** Ids of the blocks directly inside the cell, in order. */
  blockIds: string[];
};

/**
 * A tracked change inside a paragraph, by where it sits in the paragraph's
 * `text`. An insertion spans the text it added. A deletion takes no place
 * in a text read with the changes accepted: its `start` and `end` are the
 * one offset it was made at. A change of the paragraph mark sits at the
 * offset the mark stands or stood at.
 */
export type DocxBlockRevision = {
  kind: "insertion" | "deletion";
  start: number;
  end: number;
  author: string;
  date: string | null;
  /** The change is of a paragraph mark, not of text. */
  paragraphMark?: true;
};

/**
 * One block of the main story. `text` is the visible text: `\t` for a tab,
 * `\n` for a line break, U+FFFC for a footnote or endnote reference mark;
 * field results are included and field instructions are not. Offsets into
 * `text` are UTF-16 code units.
 */
export type DocxBlock = {
  /** `p<index>` for a paragraph, `t<index>` for a table. */
  id: string;
  /** Position among all blocks of the story in document order, nested ones included. */
  index: number;
  kind: "paragraph" | "table";
  text: string;
  /** The automatic list label as rendered, or null when the block is not numbered. */
  label: string | null;
  numbering: DocxBlockNumbering | null;
  styleId: string | null;
  styleName: string | null;
  outlineLevel: number | null;
  sectionIndex: number;
  /** Short hash of `text` and `label`; a plan pins a block with it. */
  hash: string;
  /** `w14:paraId` when the package states one. Informational. */
  paraId?: string;
  /** Drawings, pictures, embedded objects and equations anchored in the block. */
  inlineObjects: number;
  /**
   * How many of them are drawn shapes fixed to the page, when the block
   * holds any: a single floating shape without a picture and without text
   * of its own (a rule, a dot, a line) whose horizontal place is counted
   * from the page or a margin. Such a mark belongs to the layout of the
   * page it was drawn on; a plan may leave it out (`dropPageShapes`).
   */
  pageShapes?: number;
  /**
   * Page breaks among the paragraph's runs, when it holds any. A paragraph
   * without text can hold one: it is then all that starts the next page.
   */
  pageBreaks?: number;
  /**
   * Offsets in `text` at which the paragraph holds a field that numbers
   * itself (`AUTONUM`, `AUTONUMLGL`, `AUTONUMOUT`), when it holds any. The
   * number such a field prints is in no text: `Annex  - Summary` with one at
   * offset 6 reads `Annex 1 - Summary` on the page.
   */
  selfNumbers?: number[];
  /**
   * The tracked changes the paragraph holds, in a manifest read with the
   * changes kept (`trackedChanges: "keep"`), in the order they stand. A
   * plan takes care around them: a label is not stripped across one and a
   * reference is not placed on one.
   */
  revisions?: DocxBlockRevision[];
  /**
   * The cross-reference fields of the paragraph, in the order they stand:
   * each `REF` field whose result lies in the paragraph's text and in no
   * other field. Absent without one.
   */
  crossReferences?: DocxBlockCrossReference[];
  /**
   * The paragraph starts on a new page by its own formatting or its
   * style's (`w:pageBreakBefore`). A plan carries it over with an item's
   * `pageBreakBefore`; no other direct formatting of a paragraph comes along.
   */
  pageBreakBefore?: true;
  /**
   * The paragraph is the last of its section: the block after it opens
   * `sections[sectionIndex + 1]` of the manifest, whose `start` says whether
   * on a new page.
   */
  endsSection?: true;
  /**
   * The paragraph's mark is always hidden (`w:specVanish` in the mark's run
   * properties, a style separator): the paragraph runs on into the one
   * after it, on the same line, as a heading run into its text.
   */
  runsIn?: true;
  /**
   * The paragraph alignment in effect (`w:jc`, as written: `both`, `center`,
   * ...): the paragraph's own, else its style's with inheritance resolved.
   * Absent when neither states one.
   */
  alignment?: string;
  /**
   * How much of the paragraph's text the reader sees in bold, by its style,
   * its character styles and its runs: `all`, or `some` (a name set apart
   * from the rest of its line). Absent when none is bold. Blanks do not
   * count.
   */
  bold?: "all" | "some";
  /**
   * The space the paragraph states for itself in front of and behind it
   * (`w:spacing`, `before` and `after`), in twentieths of a point. A side
   * it does not state is left out; absent when it states neither. What its
   * style gives is not here: this is what the document set by hand.
   */
  spacing?: TemplatePlanSpacing;
  /**
   * The space in effect in front of the paragraph and behind it, in
   * twentieths of a point: each side its own, else its style's with
   * inheritance resolved, else the document defaults', else none (0). A
   * side that whichever of these decides it sets to follow the application
   * or counts in lines is no such measure and is left out. The line
   * spacing (`line`, `lineRule`) is resolved the same way; with nothing
   * stating it, single (`240`, `auto`). Present on paragraphs of the body.
   */
  spacingInEffect?: {
    before?: number;
    after?: number;
    line?: number;
    lineRule?: TemplatePlanLineRule;
  };
  /**
   * The paragraph's indent in effect, in twentieths of a point: `left` is
   * where its lines start, `firstLine` what its first line adds to that
   * (negative for a hanging indent). Each side is the paragraph's own, else
   * its list level's and its style's with inheritance resolved: the
   * level's first where the paragraph names its list itself, the style's
   * first where the style brings the list. Absent when none of them states
   * an indent.
   */
  indent?: { left: number; firstLine: number };
  /**
   * Paragraph only: the tab stops in effect, from the paragraph's style
   * (its chain resolved) and its own `w:tabs`, a stop a later tier clears
   * left out; by position. Absent when none is set.
   */
  tabStops?: DocxTabStop[];
  /** Table only: its cells in row order. */
  cells?: DocxTableCell[];
  /** Table only: every block inside the table in document order. */
  nested?: DocxBlock[];
};

export type DocxNote = { id: string; text: string };

/** Compatibility settings of a document that change how its text is laid out. */
export type DocxCompat = {
  /**
   * `w:doNotExpandShiftReturn`: a justified line that ends in a manual line
   * break keeps its spaces instead of being stretched to the margin.
   */
  doNotExpandShiftReturn: boolean;
};

/** One section of a document's main story: its page, and how it begins. */
export type DocxSection = {
  index: number;
  /**
   * How the section begins after the one before it: on the next page, an
   * even or odd one, in the next column, or on the same page. The first
   * section's value says nothing.
   */
  start: "nextPage" | "evenPage" | "oddPage" | "nextColumn" | "continuous";
  orientation: "portrait" | "landscape";
  /** Page size and margins in twentieths of a point; null where unstated. */
  size: { width: number | null; height: number | null };
  margins: {
    top: number | null;
    right: number | null;
    bottom: number | null;
    left: number | null;
  };
  /** Text columns of the section. */
  columns: number;
  /**
   * The section shows a header or footer of its own: for the other pages
   * or even pages, content other than the section before it shows there
   * (an annex's header, a signature page's footer). Absent for the first
   * section and any that shows what the one before it shows.
   */
  ownHeaders?: true;
};

export type DocxBlockManifest = {
  sha256: string;
  /** Top-level blocks of the main story in document order; a table is one block. */
  blocks: DocxBlock[];
  /**
   * The sections of the main story in order; a block names its own by
   * `sectionIndex`. A body that states no section properties of its own
   * still ends in a section: it is listed with the defaults, nothing stated.
   */
  sections: DocxSection[];
  /** Compatibility settings of the document that change how its text is laid out. */
  compat: DocxCompat;
  footnotes: DocxNote[];
  endnotes: DocxNote[];
  comments: number;
  /** Tracked insertions, deletions and moves in the main story and its notes. */
  trackedChanges: number;
  /**
   * What the document tracks, when it tracks anything: for a caller that
   * has to choose a view. Absent from a manifest read in a chosen view,
   * which tracks nothing any more.
   */
  revisions?: DocxTrackedChanges;
  /**
   * The view the manifest was read in and what was resolved for it, when
   * the caller chose one: every block, label and hash is that view's.
   */
  trackedChangesResolved?: DocxTrackedChanges & {
    view: TemplatePlanTrackedView;
  };
  /**
   * What the document tracks, on a manifest read for a plan that keeps its
   * tracked changes: the blocks are the accepted view's.
   */
  trackedChangesKept?: DocxTrackedChanges;
  warnings: string[];
};

/**
 * One of the two texts a document with tracked changes holds: with every
 * change accepted, or with every change rejected.
 */
export type TemplatePlanTrackedView = "accept" | "reject";

/**
 * What a plan does with the tracked changes of its source: formats one view
 * of them, or keeps them (`keep`). A plan that keeps them is made for the
 * accepted view's blocks; the output shows the same insertions and
 * deletions, by the same authors, and tracks nothing new. So far only
 * changes inside paragraphs are kept: a source with an inserted or deleted
 * paragraph mark, table row or cell, or a move, is refused as
 * `tracked-changes`.
 */
export type TemplatePlanTrackedChanges = TemplatePlanTrackedView | "keep";

/** The tracked changes of a document's main story and notes, by kind. */
export type DocxTrackedChanges = {
  insertions: number;
  deletions: number;
  /** Move sources and destinations. */
  moves: number;
  /** Paragraph marks the chosen view removes, each joining two paragraphs;
   *  counted for the accepted view where none was chosen. */
  paragraphMarks: number;
  /** Table rows the view removes. */
  tableRows: number;
  /** Recorded changes of formatting. */
  formattingChanges: number;
  authors: string[];
  /** The earliest and the latest date a change states, as written. */
  first: string | null;
  last: string | null;
};

export type DocxTemplateStyle = {
  styleId: string;
  name: string | null;
  type: "paragraph" | "character" | "numbering" | "table";
  basedOn: string | null;
  /** The list the style binds its paragraphs to, inheritance resolved. */
  numPr: { numId: number; ilvl: number } | null;
  outlineLvl: number | null;
  /**
   * The paragraph alignment the style states (`w:jc`), inheritance resolved;
   * null when neither the style nor one it is based on states one.
   */
  alignment: string | null;
  /**
   * Whether the style sets its text in bold (`w:b`), inheritance and the
   * document's defaults resolved.
   */
  bold: boolean;
  /**
   * The font size the style gives its text, in half-points (`w:sz`),
   * inheritance and the document's defaults resolved; null when none of
   * them states one.
   */
  size: number | null;
  /**
   * Whether the style keeps its paragraph on the page of the next one
   * (`w:keepNext`), inheritance and the document's defaults resolved.
   */
  keepNext: boolean;
  /**
   * Whether the style starts its paragraphs on a new page
   * (`w:pageBreakBefore`), inheritance and the document's defaults resolved.
   */
  pageBreakBefore: boolean;
  /**
   * The left indent the style gives its paragraphs, in twentieths of a
   * point (`w:ind`), inheritance and the document's defaults resolved; null
   * when none of them states one. A style bound to a list takes the indent
   * of its level where it states none itself.
   */
  indentLeft: number | null;
  isDefault: boolean;
};

export type DocxTemplateNumberingLevel = {
  ilvl: number;
  numFmt: string;
  lvlText: string;
  start: number;
  suff: "tab" | "space" | "nothing";
  pStyle: string | null;
  /** The level's paragraph indent in twentieths of a point; null where unstated. */
  indent: {
    left: number | null;
    hanging: number | null;
    firstLine: number | null;
  };
};

export type DocxTemplateNumbering = {
  abstractNums: {
    abstractNumId: number;
    levels: DocxTemplateNumberingLevel[];
  }[];
  nums: {
    numId: number;
    abstractNumId: number;
    overrides: { ilvl: number; startOverride: number | null }[];
  }[];
};

export type DocxTemplateField = {
  /** Package path of the part holding the field. */
  part: string;
  instruction: string;
  /** The field name in upper case, e.g. `TOC`, `REF`, `FILLIN`, `DATE`. */
  kind: string;
  /** The cached result text. */
  result: string;
  /** Main story only: the top-level block the field starts in. */
  blockId?: string;
  /**
   * Main story only: the top-level block the field ends in. A plan keeps
   * every block from `blockId` to this one, or none of them.
   */
  endBlockId?: string;
};

/** A section of a template, with the header and footer parts it names. */
export type DocxTemplateSection = DocxSection & {
  headers: { type: string; part: string | null }[];
  footers: { type: string; part: string | null }[];
};

/**
 * A text effect of the `w14` extension. One whose values show nothing can still change
 * how a consumer treats the text: a run with a 3-D scene, even the default
 * one, is drawn as a picture.
 */
export type DocxTextEffect =
  | "glow"
  | "shadow"
  | "reflection"
  | "textOutline"
  | "textFill"
  | "scene3d"
  | "props3d";

/** What the run properties an effect stands in belong to. */
export type DocxTextEffectOwner =
  | { kind: "level"; abstractNumId: number | null; ilvl: number | null }
  | { kind: "style"; styleId: string | null }
  | { kind: "defaults" }
  | { kind: "text" };

/** A text effect of a template whose values show nothing. */
export type DocxTemplateInvisibleEffect = {
  part: string;
  effect: DocxTextEffect;
  owner: DocxTextEffectOwner;
};

export type DocxTemplateBookmark = {
  name: string;
  id: string;
  part: string;
};

export type DocxTemplateInspection = Omit<DocxBlockManifest, "sections"> & {
  styles: DocxTemplateStyle[];
  numbering: DocxTemplateNumbering;
  fields: DocxTemplateField[];
  sections: DocxTemplateSection[];
  bookmarks: DocxTemplateBookmark[];
  /**
   * Text effects that show nothing, in the document, its numbering, its
   * styles, its headers and its footers. A plan's output is written without
   * them unless the plan says otherwise.
   */
  invisibleEffects: DocxTemplateInvisibleEffect[];
};

export type TemplatePlanOmitReason =
  "empty" | "sourceToc" | "pageArtifact" | "duplicateLabel";

/**
 * The list a source paragraph joins.
 *
 * A number names a list of the template. `"new"` starts a list instance of
 * its own over the definition `baseNumId` names, or over the list the item's
 * style is bound to. Items sharing a `group` share the instance the first of
 * them starts; `restartFrom` is the number that instance begins with.
 *
 * `sourceNumId` (with `numId: "new"` and nothing else) keeps the source's
 * own list: the output carries a copy of the source's list instance and its
 * definition, and every item naming the same `sourceNumId` counts in that
 * copy, as the source counts them.
 */
export type TemplatePlanNumbering = {
  numId: number | "new";
  ilvl: number;
  restartFrom?: number;
  baseNumId?: number;
  group?: string;
  sourceNumId?: number;
};

export type TemplatePlanMerge = "lineBreak" | "space" | "none";

/** A tab stop a paragraph has, in twentieths of a point from the margin. */
export type DocxTabStop = {
  position: number;
  alignment: "left" | "center" | "right" | "decimal" | "bar" | "num";
  /** The characters that fill the space up to the stop; absent for none. */
  leader?: TemplatePlanTabLeader;
};

/** The characters that fill the space in front of a tab stop. */
export type TemplatePlanTabLeader =
  "dot" | "hyphen" | "underscore" | "heavy" | "middleDot";

/**
 * A tab stop of a plan item: a position in twentieths of a point from the
 * left margin, or one with an alignment (left when absent) and a leader.
 */
export type TemplatePlanTabStop =
  | number
  | {
      position: number;
      alignment?: "left" | "center" | "right" | "decimal" | "bar";
      leader?: TemplatePlanTabLeader;
    };

/**
 * A paragraph's own indent, in twentieths of a point (`w:ind`). A side left
 * out stays what the style or the list level gives; a hanging indent and a
 * first-line indent exclude each other. `left` may be negative (into the
 * margin); the other two may not.
 */
export type TemplatePlanIndent = {
  left?: number;
  hanging?: number;
  firstLine?: number;
};

export type TemplatePlanNestedParagraph = {
  blockId: string;
  styleId?: string;
  numbering?: TemplatePlanNumbering | null;
  stripLabel?: string;
  /** As on a source item. */
  labelAsText?: boolean;
  /** As on a source item. */
  dropPageShapes?: boolean;
  /** As on a source item. */
  keepNext?: boolean;
  /** As on a source item. */
  indent?: TemplatePlanIndent;
  /** As on a source item. */
  tabStops?: TemplatePlanTabStop[];
  /** As on a source item. */
  tabStopsOnly?: true;
  /** As on a source item. */
  alignment?: TemplatePlanAlignment;
  /** As on a source item. */
  spacing?: TemplatePlanSpacing;
};

/** How a paragraph's lines are set between the margins (`w:jc`). */
export type TemplatePlanAlignment = "left" | "center" | "right" | "both";

/** How a paragraph's line spacing is counted (`w:lineRule`): `auto` in
 *  240ths of a line, `exact` and `atLeast` in twentieths of a point. */
export type TemplatePlanLineRule = "auto" | "exact" | "atLeast";

/**
 * The space in front of a paragraph and behind it (`w:spacing`), in
 * twentieths of a point, and the spacing of its lines (`line`, counted by
 * `lineRule`, `auto` when left out): at least one of them. What is left out
 * is the style's.
 */
export type TemplatePlanSpacing = {
  before?: number;
  after?: number;
  line?: number;
  lineRule?: TemplatePlanLineRule;
};

/** A page other than the template's, in twentieths of a point. */
export type TemplatePlanSectionPage = {
  orientation: "portrait" | "landscape";
  width: number;
  height: number;
  /** Left out, the template's margins stay. */
  margins?: { top: number; right: number; bottom: number; left: number };
};

/**
 * A section of the output. It is built from the template's last section:
 * the same headers, footers and every other property, with only the page
 * given here put in its place. The first-page header and a page-number
 * start stay with the document's first section alone.
 */
export type TemplatePlanSection = {
  page?: TemplatePlanSectionPage;
  /**
   * How the section begins after the one before it; `nextPage` when left
   * out. The document's first section begins the document.
   */
  start?: "nextPage" | "evenPage" | "oddPage";
};

export type TemplatePlanSourceItem = {
  kind: "source";
  blockId: string;
  hash: string;
  /** A paragraph style of the template; for a table, a table style. */
  styleId?: string;
  /** `null` takes the paragraph out of the list its style would put it in. */
  numbering?: TemplatePlanNumbering | null;
  /** The manual label at the start of the block to remove, with the space after it. */
  stripLabel?: string;
  /**
   * With `stripLabel`: a line break that follows the label goes with it,
   * and the space around that break. For a heading the source breaks behind
   * its number where the template sets number and title on one line: the
   * list then parts the two as its level says. Left out, a line break
   * behind the label stays the first character of the paragraph.
   */
  stripLabelBreak?: boolean;
  /**
   * Write the block's automatic label as text at the start of its text, with
   * the tab or space its list puts after it: for a label no list of the
   * template prints. The paragraph it leads must join no list
   * (`numbering: null`). Only a label that reads the same wherever the file
   * is opened can be written: numbers, letters and roman numerals, a
   * bullet's mark as the Unicode character it shows, not a glyph left in a
   * symbol font's private range and not a number a language spells.
   */
  labelAsText?: boolean;
  /**
   * Write the paragraph without its drawn shapes that are fixed to the page
   * (`pageShapes` of the block): marks of the page the source was laid out
   * on, which would stand at that page's places in the output. Everything
   * else the paragraph holds is placed as it is. The report counts what was
   * left out.
   */
  dropPageShapes?: boolean;
  /** Join the next item of the plan, a source paragraph, into this paragraph. */
  mergeNext?: TemplatePlanMerge;
  /**
   * Start the paragraph on a new page (`w:pageBreakBefore`): for a page the
   * source began by a break the plan does not place, by the paragraph's own
   * formatting, or by a section. Not for a table, and not for a block that
   * joins the paragraph before it.
   *
   * `false` is the same as leaving it out: nothing is written, and a style
   * of the template that starts its paragraphs on a new page still does.
   * Verification compares what the paragraph states for itself.
   */
  pageBreakBefore?: boolean;
  /**
   * Keep the paragraph on the page of the one after it (`w:keepNext`): for
   * a line that heads what follows in a style that does not say so. Not
   * for a table, and not for a block that joins the paragraph before it.
   * `false` is the same as leaving it out.
   */
  keepNext?: boolean;
  /**
   * `"source"`: the paragraph's runs show the emphasis the source's text
   * shows (bold, italic, underline, capitals, strike, raised or lowered),
   * whatever the style they go to gives: what that style gives and the
   * source did not show is switched off on the run. For a line whose words
   * the source sets apart (a party's name in bold, the rest of its line
   * plain). Left out, a run carries only what it states over its own
   * paragraph's style. Not for a table, and not for a block that joins the
   * paragraph before it.
   */
  emphasis?: "source";
  /**
   * The paragraph's own indent, over its style's and its list level's:
   * for a number written as text that hangs the way the list's would. Not
   * for a table, and not for a block that joins the paragraph before it.
   */
  indent?: TemplatePlanIndent;
  /**
   * The paragraph's own tab stops, in ascending order of position
   * (`w:tabs`): a position in twentieths of a point from the left margin
   * for a left stop (a line of a label, a tab and a value whose values are
   * to start at one position), or a stop with its alignment and leader (a
   * line of signatures laid out as the source lays it out). They are added
   * to the stops of the paragraph's style, as tab stops are in the format:
   * a stop the style sets in front of them still ends a tab, unless
   * `tabStopsOnly` clears those. Not for a table.
   */
  tabStops?: TemplatePlanTabStop[];
  /**
   * The paragraph's tab stops are `tabStops` only: every other stop its
   * style sets is cleared. Only with `tabStops`.
   */
  tabStopsOnly?: true;
  /**
   * The paragraph's own alignment (`w:jc`), over the one its style states:
   * for a line the document sets by itself, such as the text of a table
   * cell or a centred line under a title. Not for a table.
   */
  alignment?: TemplatePlanAlignment;
  /**
   * The paragraph's own outline level (`w:outlineLvl`, 0 for level 1), over
   * the one its style states: for a line the source's own contents list
   * that the template's style does not head. A contents field gathers it
   * only with its `\u` switch (`fields.contentsOutlineLevels`). Not for a
   * table.
   */
  outlineLevel?: number;
  /**
   * The paragraph's own space in front of it and behind it (`w:spacing`),
   * over what its style states: for a line the document sets tight or
   * apart by itself, such as the rows of a table. Not for a table.
   */
  spacing?: TemplatePlanSpacing;
  /**
   * The paragraph is the last of a section, described here: for a part of
   * the document whose page is another than the template's, such as a
   * landscape annex. Not for a table, a nested paragraph, or a block that
   * joins the paragraph before it. The template needs a last section of
   * its own to build from.
   */
  endsSection?: TemplatePlanSection;
  /** Table only: the paragraph style of its cells. */
  cellStyleId?: string;
  /**
   * Table only: the width the table is laid out at, in twentieths of a
   * point: the source's columns and the widths of its cells scaled to it,
   * at a fixed layout, so a table set on a wider page fills it. Left out,
   * the table keeps the source's widths.
   */
  width?: number;
  /** Table only: placement of single paragraphs inside it. */
  nested?: TemplatePlanNestedParagraph[];
};

export type TemplatePlanItem =
  | { kind: "template"; templateBlockIds: string[] }
  | TemplatePlanSourceItem
  | {
      kind: "slot";
      templateBlockId: string;
      sourceBlockIds: string[];
      /**
       * A lead of the first source block that the slot does not take: the
       * name of a field the template shows itself (`To:` in front of an
       * addressee, where the template has a cell that says so). The block
       * must start with `text`. It and the blanks behind it are dropped;
       * what follows is placed word for word and must be something.
       * `shownByTemplateBlockId` names the paragraph of the template that
       * shows the field: one the plan keeps as it is, with text. The report
       * names every lead dropped.
       */
      dropLead?: { text: string; shownByTemplateBlockId: string };
    };

export type TemplatePlanNumberingPatch = {
  abstractNumId: number;
  ilvl: number;
  numFmt?: string;
  lvlText?: string;
  start?: number;
  suff?: "tab" | "space" | "nothing";
  /**
   * Legal numbering: the level prints every counter of its text in arabic
   * numerals, its own and those of the levels above (`w:isLgl`); false
   * switches it off.
   */
  isLgl?: boolean;
  /**
   * The face the level's label is set in. Whatever else the level's run
   * properties state is kept.
   */
  font?: string;
  /**
   * The paragraph indent the level gives, in twentieths of a point. A value
   * left out keeps what the level states; `hanging` and `firstLine` exclude
   * each other, so stating one drops the other.
   */
  indent?: { left?: number; hanging?: number; firstLine?: number };
};

export type TemplatePlanReference = {
  blockId: string;
  /** The span of the block's text the field replaces. */
  start: number;
  end: number;
  targetBlockId: string;
  /** The switches of the field, e.g. `\n \t \h`. */
  instruction: string;
  /** The cached result the field is written with. */
  expectedText: string;
  /**
   * The field the reference is written as: `REF`, the default, shows the
   * target's text or number; `PAGEREF` its page (or, with a picture of
   * words alone, those words, as a drafter's link to the target). Its
   * switches may be `\h`, `\p`, a picture `\# "…"` and a format that
   * keeps the result's look.
   */
  field?: "REF" | "PAGEREF";
};

export type TemplatePlanHighlight = {
  blockId: string;
  start: number;
  end: number;
  color: string;
  note?: string;
};

/** A plan carries block ids, enums and spans; the text comes from the source. */
export type TemplatePlan = {
  version: 1;
  sourceSha256: string;
  templateSha256: string;
  /** The new main story in order. */
  body: TemplatePlanItem[];
  omit: { blockId: string; reason: TemplatePlanOmitReason }[];
  /** Applied to the output's copy of the template numbering. */
  numberingPatches?: TemplatePlanNumberingPatch[];
  references?: TemplatePlanReference[];
  highlights?: TemplatePlanHighlight[];
  fields?: {
    freezeKinds?: string[];
    updateOnOpen?: boolean;
    /**
     * Whether the template's contents fields the output keeps also gather
     * paragraphs by their own outline level (`outlineLevel` on an item):
     * the field's code gains the `\u` switch where it lacks it.
     */
    contentsOutlineLevels?: boolean;
  };
  /**
   * Compatibility settings to switch on in the output's settings, which are
   * otherwise the template's. `true` sets the setting at its place in the
   * schema's order; nothing else of the settings changes, and a setting is
   * never switched off.
   */
  compat?: { doNotExpandShiftReturn?: boolean };
  /**
   * The section the body ends with, when its page is another than the
   * template's. Left out, the template's last section closes the body as it
   * stands.
   */
  lastSection?: TemplatePlanSection;
  /**
   * The section of the template, counted from 0 in document order, the
   * output's sections are built from: its page, and the headers and
   * footers it shows. Left out, the template's last section; a template
   * whose last section is an annex or a signature page names the one that
   * holds its sample body.
   */
  bodySection?: number;
  /**
   * Paragraphs inside kept template tables that are written without their
   * text: a sample line of a header cell the document has nothing for (the
   * third line of an address). The paragraph keeps its place and its
   * properties. Each is a paragraph nested in a table the plan keeps, and
   * none is filled by a slot.
   */
  emptyTemplateBlockIds?: string[];
  /**
   * The view of a source with tracked changes the plan is made for: its
   * text with every change accepted, or with every change rejected. The
   * blocks and hashes the plan names are that view's, the output carries
   * no revision, and verification holds it to that view. Left out, a
   * source with tracked changes is refused.
   */
  trackedChanges?: TemplatePlanTrackedChanges;
  /**
   * What becomes of text effects whose values show nothing, in the parts
   * the output takes from the template: its document, numbering, styles,
   * headers and footers. `normalize`, the default, leaves them out, so text
   * that looked plain is written as text everywhere; an effect that shows
   * anything is never touched. `keep` writes those parts as they are.
   */
  textEffects?: "normalize" | "keep";
  /**
   * What becomes of the source's page headers and footers. `drop`, the
   * default, gives the output the template's alone. `keep` adds the
   * content of those the source's first section shows (text, tables,
   * pictures, fields) after the template's own content, in the header or
   * footer that shows on the same pages (first page, other pages, even
   * pages); where the template has none for those pages a new part holds
   * it. The report says where each went and what had no place.
   */
  sourceHeaders?: "drop" | "keep";
  /**
   * What becomes of the source's comments. `drop`, the default, carries
   * none. `keep` carries each comment whose reference the output places,
   * with its range where both ends are placed, and the comments part with
   * its extensions (replies, done state, people). The report counts what
   * had no place: a comment anchored in a block the plan omits, or in a
   * note or a header.
   */
  comments?: "drop" | "keep";
  /**
   * What becomes of the source's links to a place in itself (a bookmark, a
   * heading a contents line jumps to). `drop`, the default, writes their
   * text. `keep` links each to the output paragraph that stands for the
   * paragraph its bookmark marks, through the plan's own bookmark there,
   * where that paragraph is placed.
   */
  internalLinks?: "drop" | "keep";
  /**
   * What becomes of the colours the source's text states (`w:color`) and
   * the shading of its runs (`w:shd`). `drop`, the default, leaves colour
   * to the template. `keep` carries each colour that marks part of the
   * text: one that covers less than half of the source's text (a colour
   * covering more is the source's own look, the template's to set).
   */
  textColors?: "drop" | "keep";
};

/** What the output carries of the source's comments. */
export type TemplatePlanSourceComments = {
  /** Comments the output shows. */
  kept: number;
  /** Comments of the source the output does not show. */
  leftOut: number;
};

/** What the output's headers and footers carry of the source's, and what
 *  had no place. */
export type TemplatePlanSourceHeaders = {
  /** Each output header or footer that took a source part's content.
   *  `created` when the template had none for those pages. */
  kept: {
    family: "header" | "footer";
    kind: "first" | "default" | "even";
    part: string;
    paragraphs: number;
    created: boolean;
    /** The output section a later section's content went to, in a part
     *  of its own; absent for the content every section shows. */
    section?: number;
  }[];
  /** Counts of source parts and objects the output does not carry. */
  leftOut: {
    /** Parts only the source's first page shows, where the output shows
     *  its first page as the others. */
    firstPageParts: number;
    /** The same for even pages. */
    evenPageParts: number;
    /** Parts for a header or footer whose template part serves other
     *  pages that take other content. */
    sharedParts: number;
    /** Blocks that refer to an embedded object other than a picture. */
    unsupportedObjects: number;
    /** Parts a later section of the source shows that differ from those
     *  of the section the output merges it into. */
    laterSectionParts: number;
    /** Headers and footers whose source content showed on pages the
     *  template's own header or footer numbers: its page number is left
     *  out, the rest kept. */
    pageNumbers: number;
  };
  /** Output headers and footers that still show two page numbers: the
   *  template's header or footer numbers those pages and so does the
   *  source's content they took. */
  pageNumbersTwice: number;
  /** Headers where a picture of the source's content lies over a picture
   *  of the template's own (a logo on the firm's logo), as far as the
   *  pictures' places can be read from the markup: to check by eye. */
  pictureOverlaps: number;
};

export type TemplatePlanEffectCount = {
  part: string;
  effect: DocxTextEffect;
  count: number;
};

export type TemplatePlanBlockResult = {
  /** The source block. */
  blockId: string;
  /** The output block holding its text; null when the output has none. */
  outputBlockId: string | null;
  disposition: "placed" | "merged" | "slot" | "nested" | "omitted";
  text: "identical" | "mismatch" | "omitted";
  emphasis: "identical" | "mismatch" | "omitted";
  /** What `stripLabel` removed, the following space included. */
  strippedPrefix?: string;
  /**
   * The lead a slot's `dropLead` took off the block, the blanks behind it
   * included, and the kept paragraph of the template that shows the field.
   */
  droppedLead?: { text: string; shownByTemplateBlockId: string };
  /** The automatic label `labelAsText` wrote as text, without what follows it. */
  labelAsText?: string;
  /** The label the source showed: its automatic label, else the stripped one. */
  sourceLabel: string | null;
  /** The automatic label the output paragraph renders. */
  outputLabel: string | null;
  omitReason?: TemplatePlanOmitReason;
};

export type TemplatePlanReferenceResult = {
  blockId: string;
  targetBlockId: string;
  bookmark: string;
  instruction: string;
  expectedText: string;
  /** The result text the output field carries, or null when the field is missing. */
  cachedText: string | null;
  /** The source text the field replaced. */
  replacedText: string;
  /**
   * What the target's rendered label gives for a `\n` field, or the target's
   * text for a field without a number switch; null when it is not derived.
   */
  predictedText: string | null;
  status: "ok" | "missing-field" | "missing-bookmark" | "cache-mismatch";
};

export type TemplatePlanSpanCounts = {
  /** Spans in every block of the source. */
  source: number;
  /** Spans the output must show after the plan's strips, merges and references. */
  expected: number;
  /** Spans the output shows. */
  output: number;
};

export type TemplatePlanNoteCounts = {
  /** Notes in the source. */
  source: number;
  /** Notes the placed blocks refer to. */
  expected: number;
  /** Notes the output's placed blocks refer to. */
  output: number;
  identical: number;
  mismatch: number;
  /** Notes of the template's sample text that the output leaves out with
   *  it: no kept template block refers to them. */
  templateLeftOut: number;
};

export type TemplatePlanFieldLeftover = {
  part: string;
  kind: string;
  count: number;
};

export type TemplatePlanIssue = {
  code:
    | "text-mismatch"
    | "emphasis-mismatch"
    | "note-mismatch"
    | "block-missing"
    | "reference-broken"
    | "bookmark-dangling"
    | "field-unbalanced"
    | "relationship-dangling"
    | "note-dangling"
    | "numbering-dangling"
    | "style-dangling"
    | "style-mismatch"
    | "numbering-mismatch"
    | "page-start-mismatch"
    | "paragraph-format-mismatch"
    | "revision-left"
    | "section-mismatch"
    | "template-mismatch"
    | "header-mismatch"
    | "prompting-field-left"
    | "field-not-frozen"
    | "update-fields-mismatch"
    | "compat-mismatch"
    | "conformance";
  message: string;
  blockId?: string;
  part?: string;
};

export type TemplatePlanReport = {
  version: 1;
  /** True when no issue was found; an output is only returned when it is. */
  ok: boolean;
  sourceSha256: string;
  templateSha256: string;
  outputSha256: string;
  /** The view the plan chose of a source with tracked changes, and what
   *  was resolved for it. */
  trackedChanges?: DocxTrackedChanges & { view: TemplatePlanTrackedView };
  /**
   * What the source tracks, when the plan kept its tracked changes: the
   * output shows the same insertions and deletions by the same authors.
   */
  trackedChangesKept?: DocxTrackedChanges;
  /** One entry per block of the source, nested ones included, in document order. */
  blocks: TemplatePlanBlockResult[];
  counts: {
    sourceBlocks: number;
    placed: number;
    merged: number;
    omitted: number;
    templateBlocksKept: number;
    textIdentical: number;
    textMismatch: number;
    emphasisMismatch: number;
    /** Placed blocks whose source label and output label differ. */
    labelChanged: number;
    /** Placed blocks that showed a label in the source and show none: neither rendered nor written as text. */
    labelLost: number;
    /** Placed blocks whose automatic label is written as text. */
    labelAsText: number;
    /** Placed paragraphs the plan starts on a new page. */
    pageStarts: number;
    /** Placed paragraphs the plan ends a section with. */
    sectionEnds: number;
    /**
     * Empty paragraphs written between two tables the plan puts next to each
     * other, and after a table that ends the body: without one the tables
     * are one table, and a body cannot end in a table.
     */
    tableSeparators: number;
  };
  footnotes: TemplatePlanNoteCounts;
  endnotes: TemplatePlanNoteCounts;
  emphasisSpans: TemplatePlanSpanCounts;
  highlightSpans: TemplatePlanSpanCounts;
  references: {
    planned: number;
    ok: number;
    /** Fields whose cached text differs from the text they replaced. */
    textChanging: number;
    /** Fields whose cached text differs from the derived prediction. */
    predictionMismatch: number;
    results: TemplatePlanReferenceResult[];
  };
  /** What the template brought along and the plan did not replace. */
  leftovers: {
    /** Fields still live in the output, by part and kind. */
    fields: TemplatePlanFieldLeftover[];
    /** Fields the plan froze to their cached text, by part and kind. */
    frozenFields: TemplatePlanFieldLeftover[];
    /** The filler strings the caller named that the output still contains. */
    filler: { text: string; part: string; count: number }[];
    /** Template blocks the plan kept verbatim. */
    templateBlockIds: string[];
  };
  dropped: {
    comments: number;
    /** Fields of the placed source paragraphs written as their text, by
     *  kind. A field a reference of the plan writes anew over part of its
     *  result is not one of them. */
    sourceFields: { kind: string; count: number }[];
    internalHyperlinks: number;
    sectionBreaks: number;
    /** Drawn shapes fixed to the page that placed paragraphs were written
     *  without, as their items asked (`dropPageShapes`). */
    pageShapes: number;
  };
  /**
   * Text effects that show nothing: those of the template the output does
   * not carry, and those it still does.
   */
  textEffects: {
    removed: TemplatePlanEffectCount[];
    left: TemplatePlanEffectCount[];
  };
  updateFields: "set" | "cleared" | "unchanged";
  /** Present when the plan keeps the source's headers and footers. */
  sourceHeaders?: TemplatePlanSourceHeaders;
  /** Present when the plan keeps the source's comments. */
  sourceComments?: TemplatePlanSourceComments;
  conformance: {
    status: "conformant" | "invalid" | "indeterminate";
    /** The template's own status; the output may not be worse. */
    templateStatus: "conformant" | "invalid" | "indeterminate";
    issues: FolioDocxConformanceIssue[];
  };
  issues: TemplatePlanIssue[];
  warnings: string[];
};

export type ApplyTemplatePlanOptions = {
  /** Template placeholder strings the report counts in the output. */
  fillerStrings?: readonly string[];
};

export type ApplyTemplatePlanArgs = {
  source: Uint8Array;
  template: Uint8Array;
  plan: TemplatePlan;
  options?: ApplyTemplatePlanOptions;
};

export type ApplyTemplatePlanResult = {
  docx: Uint8Array;
  report: TemplatePlanReport;
};

export type VerifyTemplatePlanOutputArgs = {
  source: Uint8Array;
  template: Uint8Array;
  output: Uint8Array;
  plan: TemplatePlan;
  options?: ApplyTemplatePlanOptions;
};
