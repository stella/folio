/** The block manifest of a DOCX: its main story as addressable, hash-pinned blocks. */
import { Result } from "better-result";

import type { Style } from "../../../types/document";
import { sharedIdsInParts } from "../../ensureUniqueRevisionIds";
import { type NumberingMap, parseNumbering } from "../../numberingParser";
import { parseSectionProperties } from "../../sectionParser";
import { parseStylesPackage, type StyleMap } from "../../styleParser";
import type { XmlElement } from "../../xmlParser";
import { fieldBookmarkOf, keepsShiftReturnSpacing } from "./builders";
import {
  defaultsBaseline,
  type Emphasis,
  paragraphBaseline,
  readDirectEmphasis,
  withCharacterStyle,
  withOverride,
} from "./emphasis";
import {
  createLabelCounter,
  type LabelCounter,
  type ParagraphLabel,
} from "./labels";
import {
  guarded,
  headerFooterPaths,
  type LoadedPackage,
  loadPackage,
  readPartText,
  sha256Hex,
} from "./package";
import {
  DELETED_PARAGRAPH_MARK,
  keptRevisionObstacles,
  resolveTrackedChanges,
  withDeletedMarksJoined,
} from "./revisions";
import { sectionsWithOwnHeaders } from "./sourceHeaders";
import {
  createStoryState,
  endStory,
  type InlineAtom,
  type ParagraphRead,
  readParagraph,
  type StoryState,
  toggleOf,
  walkBlocks,
} from "./story";
import type {
  DocxBlock,
  DocxBlockCrossReference,
  DocxBlockManifest,
  DocxBlockRevision,
  DocxNote,
  DocxSection,
  DocxTableCell,
  DocxTabStop,
  TemplatePlanLineRule,
  TemplatePlanTabLeader,
  TemplatePlanTrackedChanges,
} from "./types";
import { TemplatePlanError } from "./types";
import {
  elementChildren,
  halfPointsOrNull,
  integerOrNull,
  isW,
  type RawPart,
  readRawPart,
  twipsOrNull,
  wAttr,
  wChild,
  wChildren,
  wChildVal,
} from "./xml";

const BLOCK_HASH_LENGTH = 12;

export const blockHash = (text: string, label: string | null): string =>
  sha256Hex(`${text}\u0000${label ?? ""}`).slice(0, BLOCK_HASH_LENGTH);

export type AnalyzedBlock = {
  block: DocxBlock;
  element: XmlElement;
  /** Null for a table. */
  read: ParagraphRead | null;
  label: ParagraphLabel | null;
  /** The table directly holding the block, when it is nested. */
  parentId: string | null;
  /** The top-level block the block is, or sits in. */
  topLevelId: string;
};

export type AnalyzedStory = {
  topLevel: AnalyzedBlock[];
  /** Every block in document order, nested ones included. */
  order: AnalyzedBlock[];
  byId: Map<string, AnalyzedBlock>;
  /** Paragraph blocks by the ordinal their read carries. */
  paragraphs: AnalyzedBlock[];
  state: StoryState;
  /** `w:sectPr` elements in document order, the body's own last. */
  sections: XmlElement[];
  /** Whether the body states section properties of its own. */
  hasBodySection: boolean;
  /** Names of block-level elements the walk has no reading for. */
  unreadBlocks: string[];
  warnings: string[];
};

/**
 * How much of a paragraph's text the reader sees in bold: its style's,
 * its character styles' and what its runs state, over the document's
 * defaults. Blanks do not count. Null for a paragraph without bold text.
 */
const boldShare = (
  read: ParagraphRead,
  style: Style | undefined,
  styles: StyleMap,
  defaults: Emphasis,
): "all" | "some" | null => {
  const baseline = paragraphBaseline(style, defaults);
  let inBold = 0;
  let notBold = 0;
  for (const atom of read.atoms) {
    if (atom.kind !== "text") {
      continue;
    }
    const characters = atom.text.replace(/\s/gu, "").length;
    const effective = withOverride(
      withCharacterStyle(
        baseline,
        styles.get(wChildVal(atom.runProperties, "rStyle") ?? ""),
      ),
      readDirectEmphasis(atom.runProperties),
    );
    if (effective.b) {
      inBold += characters;
    } else {
      notBold += characters;
    }
  }
  if (inBold === 0) {
    return null;
  }
  return notBold === 0 ? "all" : "some";
};

type StoryResources = {
  styles: StyleMap;
  defaultStyleId: string | null;
  /** The language the document defaults give every run, or null. */
  defaultLanguage: string | null;
  numbering: NumberingMap | null;
  /** The alignment each paragraph style states for itself (`w:jc`). */
  alignments?: ReadonlyMap<string, string>;
  /** The indent each list level states, by definition and level. */
  levelIndents?: ReadonlyMap<string, IndentSides>;
  /** The indent the document's defaults give every paragraph. */
  defaultIndent?: IndentSides;
  /** The space in front and behind each paragraph style states for itself. */
  spacings?: ReadonlyMap<string, SpacingSides>;
  /** The space in front and behind the document's defaults give. */
  defaultSpacing?: SpacingSides;
  /** The emphasis the document's defaults give every run. */
  defaultEmphasis?: Emphasis;
};

/** A side of `w:spacing`: a measure in twentieths of a point, a side set
 *  but not as such a measure (auto spacing, counted in lines), or unset. */
type SpacingSide = number | "unmeasured" | null;
/** A line spacing as written: its value and how it is counted. */
type LineSpacing = { line: number; lineRule: TemplatePlanLineRule };
type SpacingSides = {
  before: SpacingSide;
  after: SpacingSide;
  line: LineSpacing | null;
};

const NO_SPACING: SpacingSides = { before: null, after: null, line: null };

const LINE_RULES: ReadonlySet<string> = new Set(["auto", "exact", "atLeast"]);
/** The line spacing where nothing states one: single. */
const SINGLE_LINE: LineSpacing = { line: 240, lineRule: "auto" };

const SPACING_SWITCHED_ON: ReadonlySet<string> = new Set(["1", "true", "on"]);

/** The sides a `w:spacing` element sets, measured or not. */
const spacingSides = (spacing: XmlElement | null): SpacingSides => {
  const side = (name: "before" | "after"): SpacingSide => {
    if (
      SPACING_SWITCHED_ON.has(wAttr(spacing, `${name}Autospacing`) ?? "") ||
      wAttr(spacing, `${name}Lines`) !== null
    ) {
      return "unmeasured";
    }
    return twipsOrNull(wAttr(spacing, name));
  };
  const line = twipsOrNull(wAttr(spacing, "line"));
  const rule = wAttr(spacing, "lineRule") ?? "auto";
  return {
    before: side("before"),
    after: side("after"),
    line:
      line === null || line <= 0 || !LINE_RULES.has(rule)
        ? null
        : { line, lineRule: rule as TemplatePlanLineRule },
  };
};

type OpenTable = {
  analyzed: AnalyzedBlock;
  cells: DocxTableCell[];
  nested: DocxBlock[];
  cellTexts: string[][];
};

/** The heading level a style outlines its paragraphs at, 0 being the highest. */
export const styleOutlineLevel = (style: Style | undefined): number | null => {
  const outline = style?.pPr?.outlineLevel;
  return outline?.kind === "heading" ? outline.level : null;
};

const styleNameOf = (style: Style | undefined): string | null =>
  style?.name ?? null;

/** A section's page and how it begins, as its `w:sectPr` states them. */
const sectionOf = (sectPr: XmlElement, index: number): DocxSection => {
  const properties = parseSectionProperties(sectPr);
  return {
    index,
    start: properties.sectionStart ?? "nextPage",
    orientation: properties.orientation ?? "portrait",
    size: {
      width: properties.pageWidth ?? null,
      height: properties.pageHeight ?? null,
    },
    margins: {
      top: properties.marginTop ?? null,
      right: properties.marginRight ?? null,
      bottom: properties.marginBottom ?? null,
      left: properties.marginLeft ?? null,
    },
    columns: properties.columnCount ?? 1,
  };
};

type IndentSides = { left: number | null; firstLine: number | null };

const NO_INDENT: IndentSides = { left: null, firstLine: null };

const levelKey = (abstractNumId: number, ilvl: number): string =>
  `${String(abstractNumId)}:${String(ilvl)}`;

const TAB_LEADERS: ReadonlySet<string> = new Set([
  "dot",
  "hyphen",
  "underscore",
  "heavy",
  "middleDot",
]);

const isTabLeader = (value: string): value is TemplatePlanTabLeader =>
  TAB_LEADERS.has(value);

/** A stop's alignment as a manifest names it; null for a cleared stop. */
const tabAlignmentOf = (
  value: string | null,
): DocxTabStop["alignment"] | null => {
  switch (value) {
    case "left":
    case "start":
      return "left";
    case "right":
    case "end":
      return "right";
    case "center":
    case "decimal":
    case "bar":
    case "num":
      return value;
    default:
      return null;
  }
};

/**
 * The tab stops in effect: the style's, its chain resolved, under the
 * paragraph's own `w:tabs`, by position; a stop a tier clears is gone.
 */
export const tabStopsInEffect = (
  ofStyle:
    | readonly { position: number; alignment: string; leader?: string }[]
    | undefined,
  own: XmlElement | null,
): DocxTabStop[] => {
  const byPosition = new Map<number, DocxTabStop | null>();
  const set = (
    position: number,
    alignment: string | null,
    leader: string | null,
  ): void => {
    const kind = tabAlignmentOf(alignment);
    byPosition.set(
      position,
      kind === null
        ? null
        : {
            position,
            alignment: kind,
            ...(leader !== null && isTabLeader(leader) ? { leader } : {}),
          },
    );
  };
  for (const stop of ofStyle ?? []) {
    set(stop.position, stop.alignment, stop.leader ?? null);
  }
  for (const tab of wChildren(own, "tab")) {
    const position = twipsOrNull(wAttr(tab, "pos"));
    if (position !== null) {
      set(position, wAttr(tab, "val"), wAttr(tab, "leader"));
    }
  }
  return [...byPosition.values()]
    .filter((stop): stop is DocxTabStop => stop !== null)
    .toSorted((a, b) => a.position - b.position);
};

/** The sides a `w:ind` states; a hanging indent is a negative first line. */
const statedIndent = (indent: XmlElement | null): IndentSides => {
  const hanging = twipsOrNull(wAttr(indent, "hanging"));
  return {
    left: twipsOrNull(wAttr(indent, "left") ?? wAttr(indent, "start")),
    firstLine:
      hanging === null ? twipsOrNull(wAttr(indent, "firstLine")) : -hanging,
  };
};

/**
 * The indent each level of a numbering part states, by list definition and
 * level, read off the part itself. An override a list instance makes of a
 * level is not followed.
 */
const statedLevelIndents = (
  numberingPath: string | null,
  numberingXml: string | null,
): Map<string, IndentSides> => {
  const indents = new Map<string, IndentSides>();
  const part =
    numberingPath === null || numberingXml === null
      ? null
      : readRawPart(numberingPath, numberingXml);
  const definitions = wChildren(part?.root, "abstractNum");
  // A definition that only links a numbering style takes its levels from
  // the definition that style names.
  const byStyleLink = new Map<string, XmlElement>();
  for (const definition of definitions) {
    const name = wAttr(wChild(definition, "styleLink"), "val");
    if (name !== null) {
      byStyleLink.set(name, definition);
    }
  }
  for (const definition of definitions) {
    const abstractNumId = integerOrNull(wAttr(definition, "abstractNumId"));
    const link = wAttr(wChild(definition, "numStyleLink"), "val");
    const levelsFrom =
      wChildren(definition, "lvl").length === 0 && link !== null
        ? (byStyleLink.get(link) ?? definition)
        : definition;
    for (const level of wChildren(levelsFrom, "lvl")) {
      const ilvl = integerOrNull(wAttr(level, "ilvl"));
      if (abstractNumId !== null && ilvl !== null) {
        indents.set(
          levelKey(abstractNumId, ilvl),
          statedIndent(wChild(wChild(level, "pPr"), "ind")),
        );
      }
    }
  }
  return indents;
};

/** The indent the document's defaults give every paragraph. */
const statedDefaultIndent = (
  stylesPath: string | null,
  stylesXml: string | null,
): IndentSides => {
  const part =
    stylesPath === null || stylesXml === null
      ? null
      : readRawPart(stylesPath, stylesXml);
  const defaults = wChild(wChild(part?.root, "docDefaults"), "pPrDefault");
  return statedIndent(wChild(wChild(defaults, "pPr"), "ind"));
};

/** The sides a style states, as the document model holds them: a hanging
 *  indent is a negative first line. */
const modelIndent = (
  formatting:
    | {
        indentLeft?: number | undefined;
        indentFirstLine?: number | undefined;
        hangingIndent?: boolean | undefined;
      }
    | undefined,
): IndentSides => {
  const first = formatting?.indentFirstLine;
  let firstLine: number | null = null;
  if (first !== undefined) {
    firstLine = formatting?.hangingIndent === true ? -Math.abs(first) : first;
  }
  return { left: formatting?.indentLeft ?? null, firstLine };
};

/**
 * The indent in effect: each side from the first of `sources` that states
 * it. Null when none of them states a side.
 */
const indentInEffect = (
  ...sources: readonly IndentSides[]
): { left: number; firstLine: number } | null => {
  const left = sources.find((source) => source.left !== null)?.left ?? null;
  const firstLine =
    sources.find((source) => source.firstLine !== null)?.firstLine ?? null;
  return left === null && firstLine === null
    ? null
    : { left: left ?? 0, firstLine: firstLine ?? 0 };
};

/** The alignment each style of a styles part states for itself (`w:jc`). */
export const statedAlignments = (
  stylesPath: string | null,
  stylesXml: string | null,
): Map<string, string> => {
  const alignments = new Map<string, string>();
  const part =
    stylesPath === null || stylesXml === null
      ? null
      : readRawPart(stylesPath, stylesXml);
  for (const style of wChildren(part?.root, "style")) {
    const styleId = wAttr(style, "styleId");
    const alignment = wChildVal(wChild(style, "pPr"), "jc");
    if (styleId !== null && alignment !== null) {
      alignments.set(styleId, alignment);
    }
  }
  return alignments;
};

/** The alignment of the nearest style in the `basedOn` chain that states one. */
export const styleAlignment = (
  styleId: string | null,
  styles: StyleMap,
  stated: ReadonlyMap<string, string>,
): string | null => {
  const seen = new Set<string>();
  let cursor: string | undefined = styleId ?? undefined;
  while (cursor !== undefined && !seen.has(cursor)) {
    seen.add(cursor);
    const alignment = stated.get(cursor);
    if (alignment !== undefined) {
      return alignment;
    }
    cursor = styles.get(cursor)?.basedOn;
  }
  return null;
};

/**
 * The space in front and behind each style of a styles part states for
 * itself (`w:spacing`), and what the document's defaults state. A side a
 * style does not state as a measure is null.
 */
export const statedSpacings = (
  stylesPath: string | null,
  stylesXml: string | null,
): { styles: Map<string, SpacingSides>; defaults: SpacingSides } => {
  const styles = new Map<string, SpacingSides>();
  const part =
    stylesPath === null || stylesXml === null
      ? null
      : readRawPart(stylesPath, stylesXml);
  for (const style of wChildren(part?.root, "style")) {
    const styleId = wAttr(style, "styleId");
    const sides = spacingSides(wChild(wChild(style, "pPr"), "spacing"));
    if (
      styleId !== null &&
      (sides.before !== null || sides.after !== null || sides.line !== null)
    ) {
      styles.set(styleId, sides);
    }
  }
  const defaults = wChild(wChild(part?.root, "docDefaults"), "pPrDefault");
  return {
    styles,
    defaults: spacingSides(wChild(wChild(defaults, "pPr"), "spacing")),
  };
};

/**
 * The space in effect in front of a paragraph and behind it: each side its
 * own, else that of the nearest style in the `basedOn` chain that sets it,
 * else the document defaults', else none. A side that is decided by auto
 * spacing or a count of lines is no measure and is left out. The line
 * spacing comes from the first of them that states one, single without.
 */
const spacingInEffect = (
  own: SpacingSides,
  styleId: string | null,
  styles: StyleMap,
  stated: ReadonlyMap<string, SpacingSides>,
  defaults: SpacingSides,
): NonNullable<DocxBlock["spacingInEffect"]> => {
  // The paragraph, then its styles nearest first, then the defaults.
  const levels: SpacingSides[] = [own];
  const seen = new Set<string>();
  let cursor: string | undefined = styleId ?? undefined;
  while (cursor !== undefined && !seen.has(cursor)) {
    seen.add(cursor);
    const sides = stated.get(cursor);
    if (sides !== undefined) {
      levels.push(sides);
    }
    cursor = styles.get(cursor)?.basedOn;
  }
  levels.push(defaults);
  const side = (name: "before" | "after"): SpacingSide =>
    levels.find((level) => level[name] !== null)?.[name] ?? 0;
  const before = side("before");
  const after = side("after");
  const line = levels.find((level) => level.line !== null)?.line ?? SINGLE_LINE;
  return {
    ...(typeof before === "number" ? { before } : {}),
    ...(typeof after === "number" ? { after } : {}),
    line: line.line,
    lineRule: line.lineRule,
  };
};

/** What a style states of the look of its text; null where it states
 *  nothing. */
type StatedLook = {
  bold: boolean | null;
  /** In half-points. */
  size: number | null;
  keepNext: boolean | null;
  pageBreakBefore: boolean | null;
  /** In twentieths of a point. */
  indentLeft: number | null;
};

const statedLook = (
  paragraph: XmlElement | null,
  run: XmlElement | null,
): StatedLook => ({
  bold: toggleOf(wChild(run, "b")),
  size: halfPointsOrNull(wChildVal(run, "sz")),
  keepNext: toggleOf(wChild(paragraph, "keepNext")),
  pageBreakBefore: toggleOf(wChild(paragraph, "pageBreakBefore")),
  indentLeft: twipsOrNull(
    wAttr(wChild(paragraph, "ind"), "left") ??
      wAttr(wChild(paragraph, "ind"), "start"),
  ),
});

/** The look each style of the styles part states itself, by style id, and
 *  the look the document's defaults state. */
export const statedLooks = (
  stylesPath: string | null,
  stylesXml: string | null,
): { styles: Map<string, StatedLook>; defaults: StatedLook } => {
  const styles = new Map<string, StatedLook>();
  const part =
    stylesPath === null || stylesXml === null
      ? null
      : readRawPart(stylesPath, stylesXml);
  for (const style of wChildren(part?.root, "style")) {
    const styleId = wAttr(style, "styleId");
    if (styleId !== null) {
      styles.set(
        styleId,
        statedLook(wChild(style, "pPr"), wChild(style, "rPr")),
      );
    }
  }
  const defaults = wChild(part?.root, "docDefaults");
  return {
    styles,
    defaults: statedLook(
      wChild(wChild(defaults, "pPrDefault"), "pPr"),
      wChild(wChild(defaults, "rPrDefault"), "rPr"),
    ),
  };
};

/**
 * The look a style gives its text: each property from the nearest style in
 * the `basedOn` chain that states it, then from the document's defaults.
 * Without a statement text is not bold and a paragraph is not kept with the
 * next; the size and the left indent stay null, which leaves the size to
 * the application and the indent to a list level, if the style has one.
 */
export const styleLook = (
  styleId: string | null,
  styles: StyleMap,
  { styles: stated, defaults }: ReturnType<typeof statedLooks>,
): {
  bold: boolean;
  size: number | null;
  keepNext: boolean;
  pageBreakBefore: boolean;
  indentLeft: number | null;
} => {
  const look: StatedLook = {
    bold: null,
    size: null,
    keepNext: null,
    pageBreakBefore: null,
    indentLeft: null,
  };
  const seen = new Set<string>();
  let cursor: string | undefined = styleId ?? undefined;
  while (cursor !== undefined && !seen.has(cursor)) {
    seen.add(cursor);
    const own = stated.get(cursor);
    look.bold ??= own?.bold ?? null;
    look.size ??= own?.size ?? null;
    look.keepNext ??= own?.keepNext ?? null;
    look.pageBreakBefore ??= own?.pageBreakBefore ?? null;
    look.indentLeft ??= own?.indentLeft ?? null;
    cursor = styles.get(cursor)?.basedOn;
  }
  return {
    bold: look.bold ?? defaults.bold ?? false,
    size: look.size ?? defaults.size,
    keepNext: look.keepNext ?? defaults.keepNext ?? false,
    pageBreakBefore: look.pageBreakBefore ?? defaults.pageBreakBefore ?? false,
    indentLeft: look.indentLeft ?? defaults.indentLeft,
  };
};

/**
 * The sections of a story with what each states. A body without section
 * properties of its own still ends in a section, which states nothing.
 */
export const storySections = ({
  sections,
  hasBodySection,
}: AnalyzedStory): DocxSection[] => {
  const stated = sections.map(sectionOf);
  return hasBodySection
    ? stated
    : [
        ...stated,
        {
          index: stated.length,
          start: "nextPage",
          orientation: "portrait",
          size: { width: null, height: null },
          margins: { top: null, right: null, bottom: null, left: null },
          columns: 1,
        },
      ];
};

/** Sections marked where they show headers or footers of their own. */
const sectionsMarked = (
  sections: DocxSection[],
  own: ReadonlySet<number>,
): DocxSection[] => {
  for (const section of sections) {
    if (own.has(section.index)) {
      section.ownHeaders = true;
    }
  }
  return sections;
};

/** Page breaks among a paragraph's runs; a column break is not one. */
const pageBreaksOf = ({ atoms }: ParagraphRead): number =>
  atoms.filter(
    ({ kind, element }) =>
      kind === "pageBreak" && wAttr(element, "type") === "page",
  ).length;

/** Where in a paragraph's text its self-numbering fields stand. */
const selfNumbersOf = ({ atoms }: ParagraphRead): number[] => {
  const offsets: number[] = [];
  let at = 0;
  for (const { kind, text } of atoms) {
    if (kind === "selfNumber") {
      offsets.push(at);
    }
    at += text.length;
  }
  return offsets;
};

/**
 * Whether a bookmark of `read` holds all of the paragraph's content. In a
 * reading that keeps tracked changes the paragraph's own content begins
 * behind the last paragraph mark deleted in it (what stands in front is the
 * paragraph the mark ended) and ends in front of a mark somebody inserted.
 */
export const bookmarkEncloses = (
  read: ParagraphRead | null,
  name: string,
  /** Text in front of the bookmark that is no content of the paragraph's
   *  own: a label written as text. */
  lead = "",
): boolean => {
  const start = read?.bookmarks.find((bookmark) => bookmark.name === name);
  const end =
    start === undefined
      ? undefined
      : read?.bookmarkEnds.find(({ id }) => id === start.id);
  if (read === null || start === undefined || end === undefined) {
    return false;
  }
  const own =
    read.atoms.findLastIndex(
      ({ revision }) => revision?.deleted === DELETED_PARAGRAPH_MARK,
    ) + 1;
  const marked = read.atoms.at(-1)?.revision?.mark === true ? 1 : 0;
  if (end.atomIndex !== read.atoms.length - marked) {
    return false;
  }
  if (lead === "") {
    return start.atomIndex === own;
  }
  // The label stands in front of the bookmark and nothing else does: no
  // number a field counts, which is content of the paragraph's own.
  const skipped = read.atoms.slice(own, start.atomIndex);
  if (
    start.atomIndex >= own &&
    skipped.every(({ kind }) => kind !== "selfNumber") &&
    skipped.map(({ text }) => text).join("") === lead
  ) {
    return true;
  }
  // A label written in front of a paragraph mark somebody deleted stands
  // before the paragraph's own content, which then starts the bookmark.
  return (
    start.atomIndex === own &&
    read.atoms
      .slice(0, own)
      .map(({ text }) => text)
      .join("")
      .startsWith(lead)
  );
};

/** A cross-reference field before the paragraph its bookmark marks is known. */
type FieldToBookmark = Omit<
  DocxBlockCrossReference,
  "targetBlockId" | "targetWhole"
>;

/**
 * The `REF` fields of a paragraph whose result stands in its text: begun
 * and ended in it, in the code of no field and in the result of no other.
 */
const crossReferencesOf = (
  read: ParagraphRead,
  state: StoryState,
): FieldToBookmark[] => {
  const spans = new Map<
    number,
    { start: number; end: number; outermost: boolean }
  >();
  let at = 0;
  for (const { text, fields } of read.atoms) {
    const start = at;
    at += text.length;
    for (const [depth, index] of fields.entries()) {
      // A field in the result of a table of contents stands as if alone:
      // a contents line kept as text keeps its page reference.
      const outermost = fields
        .slice(0, depth)
        .every((outer) => state.fields[outer]?.kind === "TOC");
      const span = spans.get(index);
      if (span === undefined) {
        spans.set(index, { start, end: at, outermost });
      } else {
        span.end = at;
        span.outermost &&= outermost;
      }
    }
  }
  const found: FieldToBookmark[] = [];
  for (const [index, { start, end, outermost }] of spans) {
    const field = state.fields[index];
    const bookmark =
      field === undefined ? null : fieldBookmarkOf(field.instruction);
    if (
      field === undefined ||
      bookmark === null ||
      (field.kind !== "REF" && field.kind !== "PAGEREF") ||
      !field.closed ||
      field.nestedInCode ||
      !outermost ||
      start === end ||
      field.paragraphOrdinal !== read.ordinal ||
      field.endParagraphOrdinal !== read.ordinal
    ) {
      continue;
    }
    found.push({ start, end, instruction: field.instruction, bookmark });
  }
  return found;
};

/**
 * Where each bookmark of a story stands: the paragraph it starts in, where
 * it also ends there or further on, and whether it holds all of that
 * paragraph's content. A bookmark that takes its paragraph's mark along
 * ends in front of anything of the next paragraph and holds all of it when
 * it starts at the paragraph's beginning. Null for one that ends in front
 * of its start or not at all. The first bookmark of a name counts.
 */
export const bookmarkTargetsOf = (
  story: AnalyzedStory,
): Map<string, { blockId: string; whole: boolean } | null> => {
  const targets = new Map<string, { blockId: string; whole: boolean } | null>();
  const { order } = story;
  for (const [position, { block, read }] of order.entries()) {
    for (const start of read?.bookmarks ?? []) {
      if (targets.has(start.name)) {
        continue;
      }
      const end = read?.bookmarkEnds.find(({ id }) => id === start.id);
      if (end !== undefined) {
        targets.set(
          start.name,
          end.atomIndex < start.atomIndex
            ? null
            : { blockId: block.id, whole: bookmarkEncloses(read, start.name) },
        );
        continue;
      }
      const later = order
        .slice(position + 1)
        .findIndex(({ read: next }) =>
          next?.bookmarkEnds.some(({ id }) => id === start.id),
        );
      if (later === -1) {
        targets.set(start.name, null);
        continue;
      }
      const behindMark =
        later === 0 &&
        order[position + 1]?.read?.bookmarkEnds.some(
          ({ id, atomIndex }) => id === start.id && atomIndex === 0,
        ) === true;
      targets.set(start.name, {
        blockId: block.id,
        whole: behindMark && start.atomIndex === 0,
      });
    }
  }
  return targets;
};

/**
 * The tracked changes a paragraph read with them kept holds, by where they
 * sit in its text. Neighbouring pieces of one change are one entry.
 */
const revisionsOf = ({ atoms }: ParagraphRead): DocxBlockRevision[] => {
  const found: DocxBlockRevision[] = [];
  let at = 0;
  for (const { text, revision } of atoms) {
    const start = at;
    at += text.length;
    if (revision === undefined) {
      continue;
    }
    const kind = revision.kind === "ins" ? "insertion" : "deletion";
    const paragraphMark =
      revision.mark === true || revision.deleted === DELETED_PARAGRAPH_MARK;
    const last = found.at(-1);
    if (
      last !== undefined &&
      !paragraphMark &&
      last.paragraphMark === undefined &&
      last.kind === kind &&
      last.end === start &&
      last.author === revision.author &&
      last.date === revision.date
    ) {
      last.end = at;
      continue;
    }
    found.push({
      kind,
      start,
      end: at,
      author: revision.author,
      date: revision.date,
      ...(paragraphMark ? { paragraphMark: true } : {}),
    });
  }
  return found;
};

type AnalyzeStoryOptions = {
  container: XmlElement;
  resources: StoryResources;
  counter?: LabelCounter;
  /** Read inline insertions and deletions as tagged atoms. */
  keepsRevisions?: boolean;
};

/** Read the blocks under `container` into ids, text, labels and hashes. */
/**
 * An atom that is no paragraph content: zero-length text, or the atom a
 * reading that keeps revisions gives an inserted paragraph mark. Deleted text
 * kept on record is content, as it is to the editor and the document model.
 */
const isMarkOnlyAtom = (atom: InlineAtom): boolean =>
  atom.kind === "text" &&
  atom.text === "" &&
  (atom.revision === undefined || atom.revision.mark === true);

export const analyzeStory = ({
  container,
  resources,
  counter = createLabelCounter(resources),
  keepsRevisions = false,
}: AnalyzeStoryOptions): AnalyzedStory => {
  const state = createStoryState({ keepsRevisions });
  const story: AnalyzedStory = {
    topLevel: [],
    order: [],
    byId: new Map(),
    paragraphs: [],
    state,
    sections: [],
    hasBodySection: false,
    unreadBlocks: [],
    warnings: [],
  };
  const tables: OpenTable[] = [];
  let index = 0;
  let sectionIndex = 0;
  const unread = new Map<string, number>();
  // A field may name a bookmark further down: the targets are looked up
  // once the whole story is read.
  const fieldsToBookmarks = new Map<DocxBlock, FieldToBookmark[]>();

  const register = (analyzed: AnalyzedBlock): void => {
    story.order.push(analyzed);
    story.byId.set(analyzed.block.id, analyzed);
    const parent = tables.at(-1);
    if (parent === undefined) {
      story.topLevel.push(analyzed);
      return;
    }
    parent.cells.at(-1)?.blockIds.push(analyzed.block.id);
    for (const open of tables) {
      open.nested.push(analyzed.block);
    }
  };

  const noteCellText = (text: string): void => {
    tables.at(-1)?.cellTexts.at(-1)?.push(text);
  };

  /** The paragraph read last: a bookmark ending between blocks ends behind
   *  its mark. */
  let lastRead: ParagraphRead | null = null;
  walkBlocks(container, {
    bookmarkEnd: (element) => {
      const read: ParagraphRead | null = lastRead;
      if (read !== null) {
        read.bookmarkEnds.push({
          id: wAttr(element, "id") ?? "",
          atomIndex: read.atoms.length,
        });
      }
    },
    paragraph: (element) => {
      const read = readParagraph(element, state);
      lastRead = read;
      const styleId = read.styleId;
      const style = resources.styles.get(
        styleId ?? resources.defaultStyleId ?? "",
      );
      const label = counter.next({
        styleId,
        numPr: read.numPr,
        language: read.language,
        holdsOnlySectionMark:
          read.hasSectionBreak &&
          read.inlineObjects === 0 &&
          read.bookmarks.length === 0 &&
          read.bookmarkEnds.length === 0 &&
          read.atoms.every(isMarkOnlyAtom),
      });
      const id = `p${index}`;
      const block: DocxBlock = {
        id,
        index,
        kind: "paragraph",
        text: read.text,
        label: label.label,
        numbering: label.numbering,
        styleId,
        styleName: styleNameOf(style),
        outlineLevel: read.outlineLevel ?? styleOutlineLevel(style),
        sectionIndex,
        hash: blockHash(read.text, label.label),
        ...(read.paraId === null ? {} : { paraId: read.paraId }),
        inlineObjects: read.inlineObjects,
      };
      if (read.pageShapes > 0) {
        block.pageShapes = read.pageShapes;
      }
      const pageBreaks = pageBreaksOf(read);
      if (pageBreaks > 0) {
        block.pageBreaks = pageBreaks;
      }
      const selfNumbers = selfNumbersOf(read);
      if (selfNumbers.length > 0) {
        block.selfNumbers = selfNumbers;
      }
      const revisions = revisionsOf(read);
      if (revisions.length > 0) {
        block.revisions = revisions;
      }
      const references = crossReferencesOf(read, state);
      if (references.length > 0) {
        fieldsToBookmarks.set(block, references);
      }
      if (read.pageBreakBefore ?? style?.pPr?.pageBreakBefore === true) {
        block.pageBreakBefore = true;
      }
      if (read.hasSectionBreak) {
        block.endsSection = true;
      }
      if (
        toggleOf(
          wChild(wChild(wChild(read.element, "pPr"), "rPr"), "specVanish"),
        ) === true
      ) {
        block.runsIn = true;
      }
      const alignment =
        read.alignment ??
        (resources.alignments === undefined
          ? null
          : styleAlignment(
              styleId ?? resources.defaultStyleId,
              resources.styles,
              resources.alignments,
            ));
      if (alignment !== null) {
        block.alignment = alignment;
      }
      const bold =
        resources.defaultEmphasis === undefined
          ? null
          : boldShare(read, style, resources.styles, resources.defaultEmphasis);
      if (bold !== null) {
        block.bold = bold;
      }
      const { before, after } = read.spacing;
      if (before !== null || after !== null) {
        block.spacing = {
          ...(before === null ? {} : { before }),
          ...(after === null ? {} : { after }),
        };
      }
      const inEffect =
        resources.spacings === undefined
          ? undefined
          : spacingInEffect(
              spacingSides(wChild(wChild(read.element, "pPr"), "spacing")),
              styleId ?? resources.defaultStyleId,
              resources.styles,
              resources.spacings,
              resources.defaultSpacing ?? NO_SPACING,
            );
      if (inEffect !== undefined) {
        block.spacingInEffect = inEffect;
      }
      // A list the paragraph names itself gives its level's indent over
      // the style's; a list the style brings is part of the style, whose
      // own indent then stands over the level's.
      const ofLevel =
        (label.numbering === null
          ? undefined
          : resources.levelIndents?.get(
              levelKey(label.numbering.abstractNumId, label.numbering.ilvl),
            )) ?? NO_INDENT;
      const ofStyle = modelIndent(style?.pPr);
      const ofDefaults = resources.defaultIndent ?? NO_INDENT;
      const indent =
        read.numPr === undefined
          ? indentInEffect(read.indent, ofStyle, ofLevel, ofDefaults)
          : indentInEffect(read.indent, ofLevel, ofStyle, ofDefaults);
      // An indent counted in characters cannot be said in this unit.
      if (indent !== null && !read.indentInCharacters) {
        block.indent = indent;
      }
      const tabStops = tabStopsInEffect(
        style?.pPr?.tabs,
        wChild(wChild(read.element, "pPr"), "tabs"),
      );
      if (tabStops.length > 0) {
        block.tabStops = tabStops;
      }
      index += 1;
      const parent = tables.at(-1);
      const analyzed: AnalyzedBlock = {
        block,
        element,
        read,
        label,
        parentId: parent?.analyzed.block.id ?? null,
        topLevelId: tables.at(0)?.analyzed.block.id ?? id,
      };
      register(analyzed);
      story.paragraphs[read.ordinal] = analyzed;
      noteCellText(read.text);
      if (read.hasSectionBreak) {
        const sectPr = wChild(wChild(element, "pPr"), "sectPr");
        if (sectPr !== null) {
          story.sections.push(sectPr);
        }
        sectionIndex += 1;
      }
    },
    tableStart: (element) => {
      const id = `t${index}`;
      const properties = wChild(element, "tblPr");
      const styleId = wAttr(wChild(properties, "tblStyle"), "val");
      const block: DocxBlock = {
        id,
        index,
        kind: "table",
        text: "",
        label: null,
        numbering: null,
        styleId,
        styleName: styleNameOf(resources.styles.get(styleId ?? "")),
        outlineLevel: null,
        sectionIndex,
        hash: "",
        inlineObjects: 0,
        cells: [],
        nested: [],
      };
      index += 1;
      const parent = tables.at(-1);
      const analyzed: AnalyzedBlock = {
        block,
        element,
        read: null,
        label: null,
        parentId: parent?.analyzed.block.id ?? null,
        topLevelId: tables.at(0)?.analyzed.block.id ?? id,
      };
      register(analyzed);
      tables.push({ analyzed, cells: [], nested: [], cellTexts: [] });
    },
    cellStart: (row, col) => {
      const open = tables.at(-1);
      if (open === undefined) {
        return;
      }
      open.cells.push({ row, col, blockIds: [] });
      open.cellTexts.push([]);
    },
    tableEnd: () => {
      const open = tables.pop();
      if (open === undefined) {
        return;
      }
      const rows = new Map<number, string[]>();
      open.cells.forEach(({ row }, cellIndex) => {
        const texts = rows.get(row) ?? [];
        texts.push((open.cellTexts[cellIndex] ?? []).join("\n"));
        rows.set(row, texts);
      });
      const { block } = open.analyzed;
      block.text = [...rows.values()]
        .map((cells) => cells.join("\t"))
        .join("\n");
      block.cells = open.cells;
      block.nested = open.nested;
      let inlineObjects = 0;
      for (const nested of open.nested) {
        if (nested.kind === "paragraph") {
          inlineObjects += nested.inlineObjects;
        }
      }
      block.inlineObjects = inlineObjects;
      block.hash = blockHash(block.text, null);
      noteCellText(block.text);
    },
    unread: (element) => {
      const name = element.name ?? "";
      unread.set(name, (unread.get(name) ?? 0) + 1);
    },
    tracked: () => {
      state.trackedChanges += 1;
    },
  });

  if (fieldsToBookmarks.size > 0) {
    const targets = bookmarkTargetsOf(story);
    for (const [block, references] of fieldsToBookmarks) {
      block.crossReferences = references.map(
        ({ start, end, instruction, bookmark }) => {
          const target = targets.get(bookmark) ?? null;
          return {
            start,
            end,
            instruction,
            bookmark,
            targetBlockId: target?.blockId ?? null,
            targetWhole: target?.whole ?? false,
          };
        },
      );
    }
  }

  const bodySection = wChild(container, "sectPr");
  if (bodySection !== null) {
    story.sections.push(bodySection);
    story.hasBodySection = true;
  }
  for (const [name, count] of unread) {
    story.unreadBlocks.push(name);
    story.warnings.push(
      `${count} block-level ${name} element(s) are not read as blocks.`,
    );
  }
  if (state.open.length > 0 || state.strayFieldEnds > 0) {
    story.warnings.push(
      "The story holds complex field marks that do not pair up; text after an unclosed field reads as field code.",
    );
  }
  return story;
};

export type AnalyzedNote = {
  id: string;
  element: XmlElement;
  text: string;
  paragraphs: ParagraphRead[];
  /** Whether the note holds a table or another block that is not a paragraph. */
  hasOtherBlocks: boolean;
};

export type AnalyzedNotes = {
  kind: "footnotes" | "endnotes";
  path: string | null;
  part: RawPart | null;
  /** Notes with content; separators are left out. */
  notes: AnalyzedNote[];
  byId: Map<string, AnalyzedNote>;
  /** Every `w:id` the part uses, separators included. */
  usedIds: number[];
  state: StoryState;
};

const NOTE_ELEMENT = { footnotes: "footnote", endnotes: "endnote" } as const;

const analyzeNotes = (
  kind: "footnotes" | "endnotes",
  path: string | null,
  xml: string | null,
  keepsRevisions = false,
): AnalyzedNotes => {
  const notes: AnalyzedNotes = {
    kind,
    path,
    part: null,
    notes: [],
    byId: new Map(),
    usedIds: [],
    state: createStoryState({ keepsRevisions }),
  };
  if (path === null || xml === null) {
    return notes;
  }
  const part = readRawPart(path, xml);
  if (part === null) {
    // A notes part that cannot be read would lose every note it holds.
    throw new TemplatePlanError({
      message: `The notes part ${path} could not be read.`,
      code: "xml-unreadable",
      part: path,
    });
  }
  notes.part = part;
  for (const element of elementChildren(part.root)) {
    const id = wAttr(element, "id");
    if (id === null) {
      continue;
    }
    const numericId = Number.parseInt(id, 10);
    if (Number.isInteger(numericId)) {
      notes.usedIds.push(numericId);
    }
    const type = wAttr(element, "type");
    if (
      !isW(element, NOTE_ELEMENT[kind]) ||
      (type !== null && type !== "normal")
    ) {
      continue;
    }
    const paragraphs: ParagraphRead[] = [];
    let hasOtherBlocks = false;
    walkBlocks(element, {
      paragraph: (paragraph) => {
        paragraphs.push(readParagraph(paragraph, notes.state));
      },
      tableStart: () => {
        hasOtherBlocks = true;
      },
      cellStart: () => {},
      tableEnd: () => {},
      unread: () => {
        hasOtherBlocks = true;
      },
      tracked: () => {
        notes.state.trackedChanges += 1;
      },
    });
    // Each note is a story of its own.
    endStory(notes.state);
    const note: AnalyzedNote = {
      id,
      element,
      text: paragraphs.map(({ text }) => text).join("\n"),
      paragraphs,
      hasOtherBlocks,
    };
    notes.notes.push(note);
    notes.byId.set(id, note);
  }
  return notes;
};

export type AnalyzedDocument = {
  /** Text colours and run shading a plan keeps (`textColors: "keep"`), as
   *  `color:RRGGBB` and `shd:RRGGBB`; absent where it keeps none. */
  keptColors?: ReadonlySet<string>;
  pkg: LoadedPackage;
  document: RawPart;
  body: XmlElement;
  story: AnalyzedStory;
  styles: StyleMap;
  /** The emphasis the document defaults give every run. */
  defaultEmphasis: Emphasis;
  stylesPath: string | null;
  stylesXml: string | null;
  defaultStyleId: string | null;
  numbering: NumberingMap | null;
  numberingPath: string | null;
  numberingXml: string | null;
  footnotes: AnalyzedNotes;
  endnotes: AnalyzedNotes;
  manifest: DocxBlockManifest;
  /**
   * Every id the package's revisions, comments, bookmarks and other
   * annotations hold, in any story part: they share one id space, so an id
   * the plan adds avoids them all.
   */
  sharedIds: ReadonlySet<number>;
};

const noteList = ({ notes }: AnalyzedNotes): DocxNote[] =>
  notes.map(({ id, text }) => ({ id, text }));

const countComments = (xml: string | null): number => {
  if (xml === null) {
    return 0;
  }
  const part = readRawPart("comments", xml);
  return part === null
    ? 0
    : elementChildren(part.root).filter(({ name }) =>
        (name ?? "").endsWith("comment"),
      ).length;
};

/** Open a package and analyse its main story, notes, styles and numbering. */
export const analyzeDocument = async (
  bytes: Uint8Array,
  { keepsRevisions = false }: { keepsRevisions?: boolean } = {},
): Promise<Result<AnalyzedDocument, TemplatePlanError>> => {
  const loaded = await loadPackage(bytes);
  if (Result.isError(loaded)) {
    return loaded;
  }
  const pkg = loaded.value;
  const document = readRawPart(pkg.documentPath, pkg.documentXml);
  const body = document === null ? null : wChild(document.root, "body");
  if (document === null || body === null) {
    return Result.err(
      new TemplatePlanError({
        message: "The main document part has no readable body.",
        code: "xml-unreadable",
        part: pkg.documentPath,
      }),
    );
  }

  // A part the document names and the package does not hold is not the same
  // as a part the document never had: reading on would lose what it carried.
  for (const kind of [
    "styles",
    "numbering",
    "footnotes",
    "endnotes",
  ] as const) {
    const missing = pkg.missingPartPath(kind);
    if (missing !== null) {
      return Result.err(
        new TemplatePlanError({
          message: `The main document names the part ${missing}, which the package does not hold.`,
          code: "part-missing",
          part: missing,
        }),
      );
    }
  }
  const stylesPath = pkg.partPath("styles");
  const numberingPath = pkg.partPath("numbering");
  const footnotesPath = pkg.partPath("footnotes");
  const endnotesPath = pkg.partPath("endnotes");
  const commentsPath = pkg.partPath("comments");
  const texts: (string | null)[] = [];
  for (const path of [
    stylesPath,
    numberingPath,
    footnotesPath,
    endnotesPath,
    commentsPath,
    pkg.partPath("settings"),
  ]) {
    // oxlint-disable-next-line no-await-in-loop -- serialized reads keep the archive budget exact
    const text = await readPartText(pkg, path);
    if (Result.isError(text)) {
      return text;
    }
    texts.push(text.value);
  }
  const [
    stylesXml = null,
    numberingXml = null,
    footnotesXml = null,
    endnotesXml = null,
    commentsXml = null,
    settingsXml = null,
  ] = texts;
  const storyTexts = new Map<string, string>([
    [pkg.documentPath, pkg.documentXml],
  ]);
  // Styles and numbering hold the records of property changes.
  for (const [path, xml] of [
    [stylesPath, stylesXml],
    [numberingPath, numberingXml],
    [footnotesPath, footnotesXml],
    [endnotesPath, endnotesXml],
    [commentsPath, commentsXml],
  ] as const)
    if (path !== null && xml !== null) storyTexts.set(path, xml);
  for (const path of headerFooterPaths(pkg)) {
    // oxlint-disable-next-line no-await-in-loop -- serialized reads keep the archive budget exact
    const text = await readPartText(pkg, path);
    if (Result.isError(text)) {
      return text;
    }
    if (text.value !== null) storyTexts.set(path, text.value);
  }
  const sharedIds = sharedIdsInParts(storyTexts);
  if (sharedIds === undefined) {
    return Result.err(
      new TemplatePlanError({
        message:
          "A story part could not be read for the ids its annotations hold.",
        code: "xml-unreadable",
        part: pkg.documentPath,
      }),
    );
  }

  const read = Result.try({
    try: () => {
      const stylesPackage =
        stylesXml === null ? null : parseStylesPackage(stylesXml, null);
      const styles: StyleMap = stylesPackage?.styles ?? new Map();
      const defaultEmphasis = defaultsBaseline(
        stylesPackage?.styleDefinitions.docDefaults?.rPr,
      );
      const defaultStyleId =
        [...styles.values()].find(
          (style) => style.type === "paragraph" && style.default === true,
        )?.styleId ?? null;
      const numbering =
        numberingXml === null ? null : parseNumbering(numberingXml);
      const spacings = statedSpacings(stylesPath, stylesXml);
      const story = analyzeStory({
        container: body,
        resources: {
          styles,
          defaultStyleId,
          defaultLanguage:
            stylesPackage?.styleDefinitions.docDefaults?.rPr?.language?.val ??
            null,
          numbering,
          alignments: statedAlignments(stylesPath, stylesXml),
          levelIndents: statedLevelIndents(numberingPath, numberingXml),
          defaultIndent: statedDefaultIndent(stylesPath, stylesXml),
          spacings: spacings.styles,
          defaultSpacing: spacings.defaults,
          defaultEmphasis,
        },
        keepsRevisions,
      });
      const footnotes = analyzeNotes(
        "footnotes",
        footnotesPath,
        footnotesXml,
        keepsRevisions,
      );
      const endnotes = analyzeNotes(
        "endnotes",
        endnotesPath,
        endnotesXml,
        keepsRevisions,
      );
      return {
        styles,
        defaultEmphasis,
        defaultStyleId,
        numbering,
        story,
        footnotes,
        endnotes,
      };
    },
    catch: (cause) =>
      cause instanceof TemplatePlanError
        ? cause
        : new TemplatePlanError({
            message: "The DOCX parts could not be analysed.",
            code: "xml-unreadable",
            cause,
          }),
  });
  if (Result.isError(read)) {
    return read;
  }
  const {
    styles,
    defaultEmphasis,
    defaultStyleId,
    numbering,
    story,
    footnotes,
    endnotes,
  } = read.value;

  const warnings = [...story.warnings];
  const formattingRevisions =
    story.state.formattingRevisions +
    footnotes.state.formattingRevisions +
    endnotes.state.formattingRevisions;
  if (formattingRevisions > 0) {
    warnings.push(
      `${formattingRevisions} tracked formatting change(s) are not counted as tracked changes.`,
    );
  }
  const ownHeaders = await sectionsWithOwnHeaders({ pkg }, body);
  if (Result.isError(ownHeaders)) {
    return ownHeaders;
  }
  const manifest: DocxBlockManifest = {
    sha256: pkg.sha256,
    blocks: story.topLevel.map(({ block }) => block),
    sections: sectionsMarked(storySections(story), ownHeaders.value),
    compat: {
      doNotExpandShiftReturn:
        settingsXml !== null && keepsShiftReturnSpacing(settingsXml),
    },
    footnotes: noteList(footnotes),
    endnotes: noteList(endnotes),
    comments: countComments(commentsXml),
    trackedChanges:
      story.state.trackedChanges +
      footnotes.state.trackedChanges +
      endnotes.state.trackedChanges,
    warnings,
  };
  return Result.ok({
    pkg,
    document,
    body,
    story,
    styles,
    defaultEmphasis,
    stylesPath,
    stylesXml,
    defaultStyleId,
    numbering,
    numberingPath,
    numberingXml,
    footnotes,
    endnotes,
    manifest,
    sharedIds,
  });
};

/** The view a plan states, when what was handed in is shaped like a plan
 *  at all; its shape is checked where the plan is resolved. */
export const viewOf = (
  plan: unknown,
): TemplatePlanTrackedChanges | undefined => {
  const view =
    typeof plan === "object" && plan !== null && "trackedChanges" in plan
      ? plan.trackedChanges
      : undefined;
  return view === "accept" || view === "reject" || view === "keep"
    ? view
    : undefined;
};

/**
 * A source read with its tracked changes kept: the blocks are those of the
 * accepted view, and the atoms of an insertion or a deletion carry its tag,
 * a paragraph mark's among them; an inserted table row keeps its record and
 * a deleted one is set aside whole. A change that is not carried yet (a
 * table cell, a move) or cannot be tagged is refused with what stands in the
 * way, for the caller to offer one view instead.
 */
/**
 * A document read with its tracked changes kept, source or output alike:
 * deleted paragraph marks carried as deletions inside the joined paragraph,
 * inline insertions and deletions as tagged atoms. The manifest keeps the
 * hash of the bytes that were given.
 */
export const analyzeKeptForm = async (
  bytes: Uint8Array,
): Promise<Result<AnalyzedDocument, TemplatePlanError>> => {
  const joined = await withDeletedMarksJoined(bytes);
  if (Result.isError(joined)) {
    return joined;
  }
  const analyzed = await analyzeDocument(joined.value, {
    keepsRevisions: true,
  });
  if (Result.isError(analyzed)) {
    return analyzed;
  }
  return Result.ok({
    ...analyzed.value,
    manifest: { ...analyzed.value.manifest, sha256: sha256Hex(bytes) },
  });
};

const analyzeKeeping = async (
  bytes: Uint8Array,
): Promise<Result<AnalyzedDocument, TemplatePlanError>> => {
  const obstacles = await keptRevisionObstacles(bytes);
  if (Result.isError(obstacles)) {
    return obstacles;
  }
  const analyzed = await analyzeKeptForm(bytes);
  if (Result.isError(analyzed)) {
    return analyzed;
  }
  const { story, footnotes, endnotes, manifest } = analyzed.value;
  const untagged =
    story.state.untaggedRevisions +
    footnotes.state.untaggedRevisions +
    endnotes.state.untaggedRevisions;
  const { tableCells, moves } = obstacles.value.obstacles;
  const found = [
    [tableCells, "table cell change(s)"],
    [moves, "move(s)"],
    [
      untagged,
      "change(s) inside another change, a drawing or an equation, or deleted paragraph mark(s) with no paragraph to join",
    ],
  ].flatMap(([count, what]) =>
    typeof count === "number" && count > 0 ? [`${String(count)} ${what}`] : [],
  );
  if (found.length > 0) {
    return Result.err(
      new TemplatePlanError({
        code: "tracked-changes",
        message: `The tracked changes of the source cannot be kept: ${found.join(", ")}. Format one view of it instead.`,
      }),
    );
  }
  return Result.ok({
    ...analyzed.value,
    manifest: { ...manifest, trackedChangesKept: obstacles.value.tracked },
  });
};

/**
 * Analyse a source in the view a caller chose of its tracked changes, or
 * as it stands. In a view, the package that is analysed is the resolved
 * one, while the manifest keeps the hash of the bytes that were given: a
 * plan pins the file, not a rewriting of it. Without a view, a document
 * that tracks changes says what it tracks.
 */
export const analyzeSource = async (
  bytes: Uint8Array,
  view: TemplatePlanTrackedChanges | undefined,
): Promise<Result<AnalyzedDocument, TemplatePlanError>> => {
  if (view === "keep") {
    return await analyzeKeeping(bytes);
  }
  if (view === undefined) {
    const analyzed = await analyzeDocument(bytes);
    if (
      Result.isError(analyzed) ||
      analyzed.value.manifest.trackedChanges === 0
    ) {
      return analyzed;
    }
    const tracked = await resolveTrackedChanges(bytes, "accept");
    return Result.isError(tracked)
      ? analyzed
      : Result.ok({
          ...analyzed.value,
          manifest: {
            ...analyzed.value.manifest,
            revisions: tracked.value.resolved,
          },
        });
  }
  const resolved = await resolveTrackedChanges(bytes, view);
  if (Result.isError(resolved)) {
    return resolved;
  }
  const analyzed = await analyzeDocument(resolved.value.docx);
  if (Result.isError(analyzed)) {
    return analyzed;
  }
  return Result.ok({
    ...analyzed.value,
    manifest: {
      ...analyzed.value.manifest,
      sha256: sha256Hex(bytes),
      trackedChangesResolved: { view, ...resolved.value.resolved },
    },
  });
};

/**
 * Read a DOCX into the blocks a template plan addresses: ids, visible text,
 * rendered list labels, styles and a hash per block, plus its notes. With
 * `trackedChanges`, the blocks are those of that view of a document with
 * tracked changes; with `keep`, those of the accepted view, read off the
 * document as it stands, or the refusal a plan that keeps them would get.
 */
export const analyzeDocxBlocks = async (
  docx: Uint8Array,
  options: { trackedChanges?: TemplatePlanTrackedChanges } = {},
): Promise<Result<DocxBlockManifest, TemplatePlanError>> =>
  await guarded(async () =>
    (await analyzeSource(docx, options.trackedChanges)).map(
      ({ manifest }) => manifest,
    ),
  );
