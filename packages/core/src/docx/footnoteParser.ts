/**
 * Footnote/Endnote Parser - Parse footnotes.xml and endnotes.xml
 *
 * Footnotes and endnotes are stored in separate XML files within the DOCX package:
 * - word/footnotes.xml - Contains all footnote definitions
 * - word/endnotes.xml - Contains all endnote definitions
 *
 * Each note contains:
 * - An ID that matches references in document.xml (w:footnoteReference, w:endnoteReference)
 * - A type (normal, separator, continuationSeparator, continuationNotice)
 * - Content (paragraphs)
 *
 * The references in the document body are parsed by runParser as NoteReferenceContent.
 *
 * OOXML Reference:
 * - Footnote: w:footnote[@w:id][@w:type]
 * - Endnote: w:endnote[@w:id][@w:type]
 * - Content: w:p (paragraphs)
 */

import { PARSE_WARNING_CODES } from "@stll/docx-core/model";

import type {
  BlockContent,
  Endnote,
  Footnote,
  MediaFile,
  RelationshipMap,
  Theme,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { markMisplacedAutomaticNoteMarks } from "./automaticNoteMarkImport";
import { parseBlockContent } from "./blockContentParser";
import type { UnnamedParagraphIds } from "./ensureParaIds";
import type { NumberingMap } from "./numberingParser";
import { markUnnamedParagraphIds } from "./packageUnnamedParagraphIds";
import type { ParseContext } from "./parseContext";
import { type PreviewLedger, standalonePreviewLedger } from "./previewBudget";
import type { StyleMap } from "./styleParser";
import {
  collectXmlnsDeclarations,
  findChildren,
  getAttributes,
  getLocalName,
  parseXml,
  type XmlElement,
} from "./xmlParser";

// ============================================================================
// FOOTNOTE MAP INTERFACE
// ============================================================================

/**
 * Footnote map returned by parseFootnotes
 */
export type FootnoteMap = {
  /** All footnotes indexed by ID */
  byId: Map<number, Footnote>;

  /** Array of all footnotes in document order */
  footnotes: Footnote[];

  /** Get footnote by ID */
  getFootnote: (id: number) => Footnote | undefined;

  /** Check if footnote exists */
  hasFootnote: (id: number) => boolean;

  /** Get all normal (non-separator) footnotes */
  getNormalFootnotes: () => Footnote[];

  /** Get separator footnote if exists */
  getSeparator: () => Footnote | undefined;

  /** Get continuation separator if exists */
  getContinuationSeparator: () => Footnote | undefined;
};

/**
 * Endnote map returned by parseEndnotes
 */
export type EndnoteMap = {
  /** All endnotes indexed by ID */
  byId: Map<number, Endnote>;

  /** Array of all endnotes in document order */
  endnotes: Endnote[];

  /** Get endnote by ID */
  getEndnote: (id: number) => Endnote | undefined;

  /** Check if endnote exists */
  hasEndnote: (id: number) => boolean;

  /** Get all normal (non-separator) endnotes */
  getNormalEndnotes: () => Endnote[];

  /** Get separator endnote if exists */
  getSeparator: () => Endnote | undefined;

  /** Get continuation separator if exists */
  getContinuationSeparator: () => Endnote | undefined;
};

// ============================================================================
// NOTE TYPE PARSING
// ============================================================================

/**
 * Parse note type attribute
 */
function parseNoteType(
  typeAttr: string | null,
): "normal" | "separator" | "continuationSeparator" | "continuationNotice" {
  switch (typeAttr) {
    case "separator":
      return "separator";
    case "continuationSeparator":
      return "continuationSeparator";
    case "continuationNotice":
      return "continuationNotice";
    default:
      return "normal";
  }
}

function getNoteAttribute(
  element: XmlElement,
  localName: "id" | "type",
): string | null {
  for (const [name, value] of Object.entries(getAttributes(element))) {
    if (getLocalName(name) === localName) {
      return value;
    }
  }

  return null;
}

function parseNoteId(element: XmlElement): number {
  const id = getNoteAttribute(element, "id");
  if (id === null) {
    return 0;
  }

  const parsed = Number.parseInt(id, 10);
  return Number.isNaN(parsed) ? 0 : parsed;
}

// ============================================================================
// FOOTNOTE PARSING
// ============================================================================

/**
 * A note's blocks, read as every other story reads its blocks, so a child
 * the model has no type for is kept where it stood.
 */
const parseNoteBlockContent = (
  element: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  { previews, rootXmlns, context }: NotePartScope,
): BlockContent[] =>
  parseBlockContent(element, styles, theme, numbering, rels, media, {
    previews,
    rootXmlns,
    context,
  });

/** What every note of one part reads its blocks with. */
type NotePartScope = {
  previews: PreviewLedger;
  /** The part root's `xmlns:*` declarations. */
  rootXmlns: Record<string, string>;
  context: ParseContext | undefined;
};

/**
 * Parse a single footnote element (w:footnote)
 */
function parseFootnote(
  element: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  scope: NotePartScope,
): Footnote {
  const id = parseNoteId(element);
  const typeAttr = getNoteAttribute(element, "type");
  const noteType = parseNoteType(typeAttr);

  const content = parseNoteBlockContent(
    element,
    styles,
    theme,
    numbering,
    rels,
    media,
    scope,
  );

  return {
    type: "footnote",
    id,
    noteType,
    content,
  };
}

/**
 * Parse footnotes.xml
 *
 * @param footnotesXml - The raw XML content of word/footnotes.xml
 * @param styles - Parsed style map for applying styles
 * @param theme - Parsed theme for color resolution
 * @param numbering - Parsed numbering definitions for lists
 * @param rels - Relationships for resolving hyperlinks
 * @param media - Media files for images
 * @returns FootnoteMap with all footnotes
 */
export function parseFootnotes(
  footnotesXml: string | null,
  styles: StyleMap | null = null,
  theme: DeepReadonly<Theme> | null = null,
  numbering: NumberingMap | null = null,
  rels: RelationshipMap | null = null,
  media: Map<string, MediaFile> | null = null,
  context?: ParseContext,
  previews: PreviewLedger = standalonePreviewLedger(),
  unnamedIds?: UnnamedParagraphIds,
  refreshBoundControls?: (story: XmlElement) => void,
): FootnoteMap {
  const byId = new Map<number, Footnote>();
  const footnotes: Footnote[] = [];

  if (!footnotesXml) {
    return createFootnoteMap(byId, footnotes);
  }

  const doc = parseXml(footnotesXml);
  refreshBoundControls?.(doc);
  markUnnamedParagraphIds(doc, unnamedIds);

  // Find the root footnotes element
  const rootElement = doc.elements?.find(
    (el: XmlElement) =>
      el.type === "element" && getLocalName(el.name ?? "") === "footnotes",
  );

  if (!rootElement) {
    return createFootnoteMap(byId, footnotes);
  }

  // Parse all footnote elements
  const footnoteElements = findChildren(rootElement, "w", "footnote");
  const scope: NotePartScope = {
    previews,
    rootXmlns: collectXmlnsDeclarations(rootElement),
    context,
  };

  for (const fnEl of footnoteElements) {
    markMisplacedAutomaticNoteMarks({ root: fnEl, note: "footnote", context });
    const footnote = parseFootnote(
      fnEl,
      styles,
      theme,
      numbering,
      rels,
      media,
      scope,
    );
    // A `w:footnoteReference` names one `w:id`, so a repeat of an id is a note
    // nothing can reference. Word resolves such a reference to the first
    // definition; keeping the first here is also what `mergeFootnoteMaps` does,
    // and it keeps the array and the id index saying the same thing.
    if (byId.has(footnote.id)) {
      context?.warn({
        code: PARSE_WARNING_CODES.duplicateNoteId,
        element: "w:footnote",
        at: `w:id ${String(footnote.id)}`,
      });
      previews.release(footnote);
      continue;
    }
    byId.set(footnote.id, footnote);
    footnotes.push(footnote);
  }

  return createFootnoteMap(byId, footnotes);
}

/**
 * Create FootnoteMap object with helper methods
 */
function createFootnoteMap(
  byId: Map<number, Footnote>,
  footnotes: Footnote[],
): FootnoteMap {
  return {
    byId,
    footnotes,

    getFootnote(id: number): Footnote | undefined {
      return byId.get(id);
    },

    hasFootnote(id: number): boolean {
      return byId.has(id);
    },

    getNormalFootnotes(): Footnote[] {
      return footnotes.filter((fn) => fn.noteType === "normal");
    },

    getSeparator(): Footnote | undefined {
      return footnotes.find((fn) => fn.noteType === "separator");
    },

    getContinuationSeparator(): Footnote | undefined {
      return footnotes.find((fn) => fn.noteType === "continuationSeparator");
    },
  };
}

// ============================================================================
// ENDNOTE PARSING
// ============================================================================

/**
 * Parse a single endnote element (w:endnote)
 */
function parseEndnote(
  element: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  scope: NotePartScope,
): Endnote {
  const id = parseNoteId(element);
  const typeAttr = getNoteAttribute(element, "type");
  const noteType = parseNoteType(typeAttr);

  const content = parseNoteBlockContent(
    element,
    styles,
    theme,
    numbering,
    rels,
    media,
    scope,
  );

  return {
    type: "endnote",
    id,
    noteType,
    content,
  };
}

/**
 * Parse endnotes.xml
 *
 * @param endnotesXml - The raw XML content of word/endnotes.xml
 * @param styles - Parsed style map for applying styles
 * @param theme - Parsed theme for color resolution
 * @param numbering - Parsed numbering definitions for lists
 * @param rels - Relationships for resolving hyperlinks
 * @param media - Media files for images
 * @returns EndnoteMap with all endnotes
 */
export function parseEndnotes(
  endnotesXml: string | null,
  styles: StyleMap | null = null,
  theme: DeepReadonly<Theme> | null = null,
  numbering: NumberingMap | null = null,
  rels: RelationshipMap | null = null,
  media: Map<string, MediaFile> | null = null,
  context?: ParseContext,
  previews: PreviewLedger = standalonePreviewLedger(),
  unnamedIds?: UnnamedParagraphIds,
  refreshBoundControls?: (story: XmlElement) => void,
): EndnoteMap {
  const byId = new Map<number, Endnote>();
  const endnotes: Endnote[] = [];

  if (!endnotesXml) {
    return createEndnoteMap(byId, endnotes);
  }

  const doc = parseXml(endnotesXml);
  refreshBoundControls?.(doc);
  markUnnamedParagraphIds(doc, unnamedIds);

  // Find the root endnotes element
  const rootElement = doc.elements?.find(
    (el: XmlElement) =>
      el.type === "element" && getLocalName(el.name ?? "") === "endnotes",
  );

  if (!rootElement) {
    return createEndnoteMap(byId, endnotes);
  }

  // Parse all endnote elements
  const endnoteElements = findChildren(rootElement, "w", "endnote");
  const scope: NotePartScope = {
    previews,
    rootXmlns: collectXmlnsDeclarations(rootElement),
    context,
  };

  for (const enEl of endnoteElements) {
    markMisplacedAutomaticNoteMarks({ root: enEl, note: "endnote", context });
    const endnote = parseEndnote(
      enEl,
      styles,
      theme,
      numbering,
      rels,
      media,
      scope,
    );
    // First definition wins, as for footnotes above.
    if (byId.has(endnote.id)) {
      context?.warn({
        code: PARSE_WARNING_CODES.duplicateNoteId,
        element: "w:endnote",
        at: `w:id ${String(endnote.id)}`,
      });
      previews.release(endnote);
      continue;
    }
    byId.set(endnote.id, endnote);
    endnotes.push(endnote);
  }

  return createEndnoteMap(byId, endnotes);
}

/**
 * Create EndnoteMap object with helper methods
 */
function createEndnoteMap(
  byId: Map<number, Endnote>,
  endnotes: Endnote[],
): EndnoteMap {
  return {
    byId,
    endnotes,

    getEndnote(id: number): Endnote | undefined {
      return byId.get(id);
    },

    hasEndnote(id: number): boolean {
      return byId.has(id);
    },

    getNormalEndnotes(): Endnote[] {
      return endnotes.filter((en) => en.noteType === "normal");
    },

    getSeparator(): Endnote | undefined {
      return endnotes.find((en) => en.noteType === "separator");
    },

    getContinuationSeparator(): Endnote | undefined {
      return endnotes.find((en) => en.noteType === "continuationSeparator");
    },
  };
}

// Re-export note properties parsers for backward compatibility
export {
  parseFootnoteProperties,
  parseEndnoteProperties,
} from "./notePropertiesParser";

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

/**
 * Check if a footnote is a separator (not regular content)
 */
export function isSeparatorFootnote(footnote: Footnote): boolean {
  return (
    footnote.noteType === "separator" ||
    footnote.noteType === "continuationSeparator" ||
    footnote.noteType === "continuationNotice"
  );
}

/**
 * Check if an endnote is a separator (not regular content)
 */
export function isSeparatorEndnote(endnote: Endnote): boolean {
  return (
    endnote.noteType === "separator" ||
    endnote.noteType === "continuationSeparator" ||
    endnote.noteType === "continuationNotice"
  );
}

// Note: display numbers are NOT derivable from footnotes.xml file order.
// Word numbers notes by reference order in the document body; see
// `resolveNoteLabels` in `layout-bridge/convert/noteNumbering.ts`.

/**
 * Create an empty footnote map
 */
export function createEmptyFootnoteMap(): FootnoteMap {
  return createFootnoteMap(new Map(), []);
}

/**
 * Create an empty endnote map
 */
export function createEmptyEndnoteMap(): EndnoteMap {
  return createEndnoteMap(new Map(), []);
}

/**
 * Merge multiple footnote maps (e.g., from different documents)
 */
export function mergeFootnoteMaps(...maps: FootnoteMap[]): FootnoteMap {
  const byId = new Map<number, Footnote>();
  const footnotes: Footnote[] = [];

  for (const map of maps) {
    for (const fn of map.footnotes) {
      if (!byId.has(fn.id)) {
        byId.set(fn.id, fn);
        footnotes.push(fn);
      }
    }
  }

  return createFootnoteMap(byId, footnotes);
}

/**
 * Merge multiple endnote maps (e.g., from different documents)
 */
export function mergeEndnoteMaps(...maps: EndnoteMap[]): EndnoteMap {
  const byId = new Map<number, Endnote>();
  const endnotes: Endnote[] = [];

  for (const map of maps) {
    for (const en of map.endnotes) {
      if (!byId.has(en.id)) {
        byId.set(en.id, en);
        endnotes.push(en);
      }
    }
  }

  return createEndnoteMap(byId, endnotes);
}
