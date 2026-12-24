/**
 * Document Body Parser - Parse document.xml body content
 *
 * Parses the main document body (w:body) containing paragraphs, tables,
 * and section properties. Also detects template variables {{...}}.
 *
 * OOXML Reference:
 * - Root: w:document
 * - Body: w:body
 * - Content: w:p (paragraphs), w:tbl (tables), w:sdt (structured document tags)
 * - Final section properties: w:body/w:sectPr
 */

import { panic } from "better-result";

import type {
  BlockContent,
  DocumentBackground,
  DocumentBody,
  MediaFile,
  Paragraph,
  RelationshipMap,
  Section,
  SectionProperties,
  Table,
  Theme,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { markMisplacedAutomaticNoteMarks } from "./automaticNoteMarkImport";
import { parseBlockContent } from "./blockContentParser";
import type { NumberingMap } from "./numberingParser";
import { getParagraphText } from "./paragraphParser";
import type { ParseContext } from "./parseContext";
import { type PreviewLedger, standalonePreviewLedger } from "./previewBudget";
import {
  getDefaultSectionProperties,
  parseSectionProperties,
} from "./sectionParser";
import type { StyleMap } from "./styleParser";
import { parseThemeColorAttribute } from "./themeColorAttribute";
import { captureVerbatimXml } from "./verbatimCapture";
import {
  collectXmlnsDeclarations,
  findChild,
  findChildByNamespaceUri,
  getAttributeByNamespaceUri,
  getLocalName,
  getNamespaceUri,
  NAMESPACES,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "./xmlParser";
import type { XmlElement } from "./xmlParser";

// ============================================================================
// TEMPLATE VARIABLE DETECTION
// ============================================================================

/**
 * Regular expression to match template variables {{...}}
 */
const TEMPLATE_VARIABLE_REGEX = /\{(?<name>[a-zA-Z_][a-zA-Z0-9_\-.]*)\}/gu;

/**
 * Extract template variables from text
 *
 * @param text - Text to search for variables
 * @returns Array of unique variable names (without braces)
 */
export function extractTemplateVariables(text: string): string[] {
  const variables: string[] = [];
  let match: RegExpExecArray | null;

  // Reset regex state
  TEMPLATE_VARIABLE_REGEX.lastIndex = 0;

  while ((match = TEMPLATE_VARIABLE_REGEX.exec(text)) !== null) {
    // SAFETY: named group always present when regex matches
    const varName = match.groups!["name"]!.trim();
    if (varName && !variables.includes(varName)) {
      variables.push(varName);
    }
  }

  return variables;
}

/**
 * Extract all template variables from document content
 *
 * @param content - Array of paragraphs and tables
 * @returns Array of unique variable names
 */
export function extractAllTemplateVariables(content: BlockContent[]): string[] {
  const variables: string[] = [];

  for (const block of content) {
    if (block.type === "paragraph") {
      const text = getParagraphText(block);
      const vars = extractTemplateVariables(text);
      for (const v of vars) {
        if (!variables.includes(v)) {
          variables.push(v);
        }
      }
    } else if (block.type === "table") {
      // Recursively check table cells
      const tableVars = extractTableVariables(block);
      for (const v of tableVars) {
        if (!variables.includes(v)) {
          variables.push(v);
        }
      }
    } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      for (const v of extractAllTemplateVariables(block.content)) {
        if (!variables.includes(v)) {
          variables.push(v);
        }
      }
    }
  }

  return variables;
}

/**
 * Extract template variables from a table
 */
function extractTableVariables(table: Table): string[] {
  const variables: string[] = [];

  for (const row of table.rows) {
    for (const cell of row.cells) {
      for (const cellContent of cell.content) {
        if (cellContent.type === "paragraph") {
          const text = getParagraphText(cellContent);
          const vars = extractTemplateVariables(text);
          for (const v of vars) {
            if (!variables.includes(v)) {
              variables.push(v);
            }
          }
        } else if (cellContent.type === "table") {
          const nestedVars = extractTableVariables(cellContent);
          for (const v of nestedVars) {
            if (!variables.includes(v)) {
              variables.push(v);
            }
          }
        } else if (
          cellContent.type === "blockSdt" ||
          cellContent.type === "blockCustomXml"
        ) {
          for (const v of extractAllTemplateVariables(cellContent.content)) {
            if (!variables.includes(v)) {
              variables.push(v);
            }
          }
        }
      }
    }
  }

  return variables;
}

// ============================================================================
// SECTION BUILDING
// ============================================================================

type StoryBlock = Exclude<
  BlockContent,
  { type: "blockSdt" | "blockCustomXml" }
>;

/**
 * The blocks of a story, in reading order, with those inside block
 * containers: `w:sdtContent` and `w:customXml` hold the same paragraphs as the
 * body (ECMA-376-1, 17.5.2 and 17.5.1), so one of them ends a section there
 * too. A table comes as one block, since no paragraph in a cell ends a section
 * of the body.
 */
function* storyBlocks(content: readonly BlockContent[]): Generator<StoryBlock> {
  for (const block of content) {
    if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      yield* storyBlocks(block.content);
    } else {
      yield block;
    }
  }
}

/**
 * Build sections from content based on section properties in paragraphs
 *
 * In OOXML, sections are delimited by:
 * 1. w:pPr/w:sectPr within a paragraph (marks end of a section)
 * 2. w:body/w:sectPr (final section properties)
 *
 * A block container is never split: it belongs whole to the section it opens
 * in, and a section that starts and ends inside it holds no block of its own.
 *
 * @param content - All block content
 * @param finalSectPr - Final section properties from body
 * @returns Array of sections
 */
export function buildSections(
  content: BlockContent[],
  finalSectPr: SectionProperties | undefined,
): Section[] {
  const sections: Section[] = [];
  let currentSectionContent: BlockContent[] = [];

  // Whether a block, in a container or not, follows the last section's end.
  let isSectionOpen = false;

  for (const block of content) {
    currentSectionContent.push(block);
    isSectionOpen = true;

    for (const inner of storyBlocks([block])) {
      if (inner.type !== "paragraph" || inner.sectionProperties === undefined) {
        isSectionOpen = true;
        continue;
      }
      isSectionOpen = false;
      sections.push({
        properties: inner.sectionProperties,
        content: currentSectionContent,
      });
      currentSectionContent = [];
    }
  }

  // Add final section with remaining content
  if (isSectionOpen || sections.length === 0) {
    sections.push({
      properties: finalSectPr ?? getDefaultSectionProperties(),
      content: currentSectionContent,
    });
  }

  return sections;
}

/**
 * Rebuild a body's sections over its blocks once a normaliser removed some,
 * as a reopen of the saved body reads them: a final section left holding
 * nothing goes, as it does when a body ends with a section-ending paragraph.
 */
export const rebuildBodySections = (documentBody: DocumentBody): void => {
  const { sections } = documentBody;
  if (!sections) return;
  const rebuilt = buildSections(
    documentBody.content,
    documentBody.finalSectionProperties,
  );
  // Removing blocks never ends a section, so each kept section keeps its own
  // record and properties; only one left empty at the end can go.
  if (rebuilt.length > sections.length)
    panic("Removing blocks cannot add a section");
  for (const [index, section] of rebuilt.entries()) {
    const kept = sections[index];
    if (kept) kept.content = section.content;
  }
  sections.length = rebuilt.length;
};

/**
 * Some producers place the body-level sectPr before all content. Consumers
 * apply section properties in source order, but canonical serialization moves
 * the body-level sectPr to the end and would therefore reverse the effective
 * formats around paragraph section breaks.
 *
 * Rotate that leading property through the canonical paragraph-break slots so
 * serialization repairs the element order without changing the observed
 * section sequence.
 */
function canonicalizeLeadingBodySectionProperties(
  bodyElement: XmlElement,
  body: DocumentBody,
): void {
  const firstBodyChild = bodyElement.elements?.find(
    ({ type }) => type === "element",
  );
  if (
    getLocalName(firstBodyChild?.name) !== "sectPr" ||
    body.finalSectionProperties === undefined
  ) {
    return;
  }

  let nextProperties = body.finalSectionProperties;
  for (const block of storyBlocks(body.content)) {
    if (block.type !== "paragraph" || block.sectionProperties === undefined) {
      continue;
    }
    const currentProperties = block.sectionProperties;
    block.sectionProperties = nextProperties;
    nextProperties = currentProperties;
  }
  body.finalSectionProperties = nextProperties;
}

/** Read the page background declared directly under `w:document`. */
export function parseDocumentBackground(
  documentEl: XmlElement,
  context: ParseContext | undefined,
): DocumentBackground | undefined {
  const element = findChildByNamespaceUri(
    documentEl,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "background",
  );
  if (!element) {
    return undefined;
  }

  const background: DocumentBackground = {};
  const color = getAttributeByNamespaceUri(
    element,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "color",
  );
  if (color === "auto") {
    background.color = { auto: true };
  } else if (color !== null) {
    background.color = { rgb: color };
  }

  const themeColor = parseThemeColorAttribute({
    raw: getAttributeByNamespaceUri(
      element,
      WORDPROCESSINGML_NAMESPACE_URIS,
      "themeColor",
    ),
    element: element.name ?? "w:background",
    context,
  });
  if (themeColor !== undefined) {
    background.themeColor = themeColor;
  }

  const themeTint = getAttributeByNamespaceUri(
    element,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "themeTint",
  );
  if (themeTint !== null) {
    background.themeTint = themeTint;
  }
  const themeShade = getAttributeByNamespaceUri(
    element,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "themeShade",
  );
  if (themeShade !== null) {
    background.themeShade = themeShade;
  }

  const drawing = findChildByNamespaceUri(
    element,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "drawing",
  );
  if (drawing) {
    background.drawing = { rawXml: captureVerbatimXml(drawing) };
  }
  return background;
}

// In this narrow shape the body model contains only paragraphs. Its paragraph
// reader cannot apply a section break, capture a preserved child, or allocate
// a preview. The XML reader still applies all of its document limits.
type PlainChildren = { readonly [name: string]: PlainChildren };
const NO_CHILDREN: PlainChildren = {};
const TEXT_RUN: PlainChildren = {
  rPr: NO_CHILDREN,
  t: NO_CHILDREN,
  delText: NO_CHILDREN,
};
const REVISION_RUNS: PlainChildren = { r: TEXT_RUN };
const MARK_PROPERTIES: PlainChildren = { ins: NO_CHILDREN, del: NO_CHILDREN };
const PLAIN_PARAGRAPH: PlainChildren = {
  pPr: { rPr: MARK_PROPERTIES },
  r: TEXT_RUN,
  ins: REVISION_RUNS,
  del: REVISION_RUNS,
};
const matchesPlainChildren = (
  parent: XmlElement,
  shape: PlainChildren,
): boolean => {
  for (const child of parent.elements ?? []) {
    if (child.type !== "element") continue;
    if (getNamespaceUri(child) !== NAMESPACES.w) return false;
    const name = getLocalName(child.name);
    const children = Object.hasOwn(shape, name) ? shape[name] : undefined;
    if (children === undefined || !matchesPlainChildren(child, children))
      return false;
  }
  return true;
};

/** A Word paragraph that cannot change body metadata or contribute a barrier. */
export const isPlainDocumentMetadataParagraph = (
  paragraph: XmlElement,
): boolean =>
  getNamespaceUri(paragraph) === NAMESPACES.w &&
  matchesPlainChildren(paragraph, PLAIN_PARAGRAPH);

/** Read the section properties attached to the body itself. */
export const parseFinalBodySectionProperties = (
  body: XmlElement,
  context?: ParseContext,
): SectionProperties | undefined => {
  const finalSectPr = findChild(body, "w", "sectPr");
  return finalSectPr ? parseSectionProperties(finalSectPr, context) : undefined;
};

// ============================================================================
// MAIN PARSER
// ============================================================================

/**
 * Parse document.xml body content
 *
 * @param xml - Raw XML content of document.xml
 * @param styles - Parsed style map
 * @param theme - Parsed theme
 * @param numbering - Parsed numbering definitions
 * @param rels - Document relationships
 * @param media - Media files
 * @param context - Where normalisations are reported
 * @param previews - The ledger of the package this body belongs to; a body
 *   read on its own charges its previews to no package
 * @returns DocumentBody with content, sections, and template variables
 */
export function parseDocumentBody(
  xml: string,
  styles: StyleMap | null = null,
  theme: DeepReadonly<Theme> | null = null,
  numbering: NumberingMap | null = null,
  rels: RelationshipMap | null = null,
  media: Map<string, MediaFile> | null = null,
  context?: ParseContext,
  previews: PreviewLedger = standalonePreviewLedger(),
): DocumentBody {
  if (!xml) return { content: [] };
  return parseDocumentBodyTree({
    doc: parseXml(xml),
    styles,
    theme,
    numbering,
    rels,
    media,
    context,
    previews,
  });
}

type ParsedDocumentBodyOptions = {
  doc: XmlElement;
  styles: StyleMap | null;
  theme: DeepReadonly<Theme> | null;
  numbering: NumberingMap | null;
  rels: RelationshipMap | null;
  media: Map<string, MediaFile> | null;
  context?: ParseContext | undefined;
  previews: PreviewLedger;
};

/** Consume the same tree the import identity pass repaired. */
export const parseDocumentBodyTree = ({
  doc,
  styles,
  theme,
  numbering,
  rels,
  media,
  context,
  previews,
}: ParsedDocumentBodyOptions): DocumentBody => {
  const result: DocumentBody = { content: [] };

  // Find root document element (w:document), under whatever prefix — or
  // default namespace — the part binds WordprocessingML to.
  const documentEl = (doc.elements ?? []).find(
    (el: XmlElement) =>
      el.type === "element" && getLocalName(el.name ?? "") === "document",
  );
  if (!documentEl) {
    return result;
  }

  const background = parseDocumentBackground(documentEl, context);
  if (background !== undefined) {
    result.background = background;
  }

  // Find body element (w:body)
  const bodyEl = findChild(documentEl, "w", "body");
  if (!bodyEl) {
    return result;
  }
  markMisplacedAutomaticNoteMarks({ root: bodyEl, context });

  // Parse all block content (paragraphs, tables). The root `xmlns:*`
  // declarations travel with it so a captured VML `w:pict` replay stays
  // self-contained under non-canonical namespace prefixes.
  result.content = parseBlockContent(
    bodyEl,
    styles,
    theme,
    numbering,
    rels,
    media,
    {
      rootXmlns: collectXmlnsDeclarations(documentEl),
      context,
      previews,
    },
  );

  // Parse final section properties (w:body/w:sectPr)
  const finalSectionProperties = parseFinalBodySectionProperties(
    bodyEl,
    context,
  );
  if (finalSectionProperties !== undefined)
    result.finalSectionProperties = finalSectionProperties;

  canonicalizeLeadingBodySectionProperties(bodyEl, result);

  // Build sections from content
  result.sections = buildSections(
    result.content,
    result.finalSectionProperties,
  );

  return result;
};

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

/**
 * Get all paragraphs from document body (flattened)
 */
export function getAllParagraphs(body: DocumentBody): Paragraph[] {
  const paragraphs: Paragraph[] = [];

  for (const block of body.content) {
    if (block.type === "paragraph") {
      paragraphs.push(block);
    } else if (block.type === "table") {
      // Get paragraphs from table cells
      paragraphs.push(...getTableParagraphs(block));
    } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      paragraphs.push(...getParagraphsFromBlocks(block.content));
    }
  }

  return paragraphs;
}

const getParagraphsFromBlocks = (
  blocks: readonly BlockContent[],
): Paragraph[] => {
  const paragraphs: Paragraph[] = [];
  for (const block of blocks) {
    if (block.type === "paragraph") {
      paragraphs.push(block);
    } else if (block.type === "table") {
      paragraphs.push(...getTableParagraphs(block));
    } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      paragraphs.push(...getParagraphsFromBlocks(block.content));
    }
  }
  return paragraphs;
};

/**
 * Get all paragraphs from a table (recursively)
 */
function getTableParagraphs(table: Table): Paragraph[] {
  const paragraphs: Paragraph[] = [];

  for (const row of table.rows) {
    for (const cell of row.cells) {
      for (const content of cell.content) {
        if (content.type === "paragraph") {
          paragraphs.push(content);
        } else if (content.type === "table") {
          paragraphs.push(...getTableParagraphs(content));
        } else if (
          content.type === "blockSdt" ||
          content.type === "blockCustomXml"
        ) {
          paragraphs.push(...getParagraphsFromBlocks(content.content));
        }
      }
    }
  }

  return paragraphs;
}

/**
 * Get all tables from document body
 */
export function getAllTables(body: DocumentBody): Table[] {
  const tables: Table[] = [];

  for (const block of body.content) {
    if (block.type === "table") {
      tables.push(block);
      // Also get nested tables
      tables.push(...getNestedTables(block));
    } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      tables.push(...getTablesFromBlocks(block.content));
    }
  }

  return tables;
}

const getTablesFromBlocks = (blocks: readonly BlockContent[]): Table[] => {
  const tables: Table[] = [];
  for (const block of blocks) {
    if (block.type === "table") {
      tables.push(block, ...getNestedTables(block));
    } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      tables.push(...getTablesFromBlocks(block.content));
    }
  }
  return tables;
};

/**
 * Get nested tables from a table (recursively)
 */
function getNestedTables(table: Table): Table[] {
  const tables: Table[] = [];

  for (const row of table.rows) {
    for (const cell of row.cells) {
      for (const content of cell.content) {
        if (content.type === "table") {
          tables.push(content);
          tables.push(...getNestedTables(content));
        } else if (
          content.type === "blockSdt" ||
          content.type === "blockCustomXml"
        ) {
          tables.push(...getTablesFromBlocks(content.content));
        }
      }
    }
  }

  return tables;
}

/**
 * Count total paragraphs in document
 */
export function getParagraphCount(body: DocumentBody): number {
  return getAllParagraphs(body).length;
}

/**
 * Get section count
 */
export function getSectionCount(body: DocumentBody): number {
  return body.sections?.length ?? 1;
}

/**
 * Check if document has template variables
 */
export function hasTemplateVariables(body: DocumentBody): boolean {
  return extractAllTemplateVariables(body.content).length > 0;
}
