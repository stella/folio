import { panic } from "better-result";

import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  paragraphsThroughTextBoxes,
  type ReplaceInlineOp,
} from "@stll/docx-core/ops";

import {
  computePageNumber,
  formatDate,
  getFormatSwitch,
  type ParsedFieldInstruction,
  parseFieldInstruction,
} from "../docx/fieldParser";
import { formatOoxmlCounter } from "../docx/ooxmlCounterFormatter";
import { withInlineContentRewritten } from "../docx/paragraphTraversal";
import {
  applyTextFormatSwitch,
  evaluateCompareField,
  evaluateFormulaExpression,
  evaluateIfField,
  type TableCellContext,
} from "../fields/expressionEvaluator";
import { formatRelativePosition } from "../fields/relativePositionLabels";
import type { Layout } from "../layout-engine/types";
import type {
  BlockContent,
  ComplexField,
  Document,
  NumberFormat,
  Paragraph,
  ParagraphContent,
  Run,
  SimpleField,
  StyleDefinitions,
  Table,
  TextFormatting,
  TrackedChangeInfo,
  TrackedRunChange,
} from "../types/document";

type Field = SimpleField | ComplexField;

const MAX_UPDATE_PASSES = 3;
const MAX_NESTED_FIELD_DEPTH = 8;

const isField = (item: ParagraphContent): item is Field =>
  item.type === "simpleField" || item.type === "complexField";

const isRemoval = (item: ParagraphContent): boolean =>
  item.type === "deletion" || item.type === "moveFrom";

/**
 * Whether `w:documentProtection` blocks updating fields in the document body.
 * Enforced `readOnly`, `comments`, and `forms` modes forbid body edits;
 * `trackedChanges` allows updates recorded as tracked revisions.
 */
export function isFieldUpdateBlocked(document: Document): boolean {
  const protection = document.package.settings?.documentProtection;
  if (!protection?.enforcement) return false;
  return (
    protection.edit === "readOnly" ||
    protection.edit === "comments" ||
    protection.edit === "forms"
  );
}

/**
 * Whether field updates must be recorded as tracked revisions (suggesting mode
 * or enforced `trackedChanges` document protection).
 */
export function isFieldUpdateTracked(
  document: Document,
  editingMode: "editing" | "suggesting",
): boolean {
  if (editingMode === "suggesting") return true;
  const settings = document.package.settings;
  if (settings?.enforcedReview === "trackedChanges") return true;
  return (
    settings?.documentProtection?.enforcement === true &&
    settings.documentProtection.edit === "trackedChanges"
  );
}

// ============================================================================
// TEXT & LANGUAGE EXTRACTION
// ============================================================================

const runText = (run: Run): string =>
  run.content
    .map((child) => {
      if (child.type === "text") return child.text;
      if (child.type === "tab") return "\t";
      return "";
    })
    .join("");

const contentVisibleText = (content: readonly ParagraphContent[]): string => {
  let out = "";
  for (const item of content) {
    out += itemVisibleText(item);
  }
  return out;
};

const itemVisibleText = (item: ParagraphContent): string => {
  if (item.type === "run") return runText(item);
  if (isRemoval(item)) return "";
  if (item.type === "complexField") {
    return item.fieldResult.map(runText).join("");
  }
  const parts: string[] = [];
  withInlineContentRewritten(item, (children) => {
    parts.push(contentVisibleText(children));
    return children;
  });
  return parts.join("");
};

const displayTextOf = (field: Field): string =>
  field.type === "simpleField"
    ? contentVisibleText(field.content)
    : field.fieldResult.map(runText).join("");

const firstRunOf = (items: readonly ParagraphContent[]): Run | undefined => {
  for (const item of items) {
    if (item.type === "run") return item;
    if (isRemoval(item)) continue;
    if (
      item.type === "insertion" ||
      item.type === "moveTo" ||
      item.type === "inlineWrapper" ||
      item.type === "inlineSdt"
    ) {
      const nested = firstRunOf(item.content);
      if (nested !== undefined) return nested;
    } else if (item.type === "hyperlink") {
      const nested = firstRunOf(item.children);
      if (nested !== undefined) return nested;
    }
  }
  return undefined;
};

const extractLang = (
  formatting: TextFormatting | undefined,
): string | undefined =>
  formatting?.language?.val ??
  formatting?.language?.eastAsia ??
  formatting?.language?.bidi;

const resolveFieldLanguage = (
  field: Field,
  paragraph: Paragraph,
  styles: StyleDefinitions | undefined,
): string | undefined => {
  const resultRun =
    field.type === "simpleField"
      ? firstRunOf(field.content)
      : field.fieldResult.at(0);
  const fromResult = extractLang(resultRun?.formatting);
  if (fromResult) return fromResult;

  if (field.type === "complexField") {
    const fromField = extractLang(field.formatting);
    if (fromField) return fromField;
    for (const codeRun of field.fieldCode) {
      const fromCode = extractLang(codeRun.formatting);
      if (fromCode) return fromCode;
    }
  }

  const fromPara = extractLang(paragraph.formatting?.runProperties);
  if (fromPara) return fromPara;

  const styleId = paragraph.formatting?.styleId;
  if (styleId && styles) {
    const style = styles.styles.find((s) => s.styleId === styleId);
    const fromStyle = extractLang(style?.runProperties);
    if (fromStyle) return fromStyle;
  }

  return extractLang(styles?.docDefaults?.runProperties);
};

const resultRun = (field: Field, text: string): Run => {
  const first =
    field.type === "simpleField"
      ? firstRunOf(field.content)
      : field.fieldResult.at(0);
  const formatting =
    first?.formatting ??
    (field.type === "complexField" ? field.formatting : undefined);
  return {
    type: "run",
    ...(formatting === undefined ? {} : { formatting }),
    content: [{ type: "text", text }],
  };
};

const withDisplayText = <F extends Field>(field: F, text: string): F =>
  field.type === "simpleField"
    ? { ...field, content: [resultRun(field, text)] }
    : { ...field, fieldResult: [resultRun(field, text)] };

// ============================================================================
// REVISION ID SCANNER
// ============================================================================

function maxRevisionIdInItem(item: ParagraphContent): number {
  let max = 0;
  if (
    item.type === "insertion" ||
    item.type === "deletion" ||
    item.type === "moveFrom" ||
    item.type === "moveTo"
  ) {
    max = item.info.id;
    const childMax = maxRevisionIdInContent(item.content);
    if (childMax > max) max = childMax;
    return max;
  }
  withInlineContentRewritten(item, (children) => {
    const childMax = maxRevisionIdInContent(children);
    if (childMax > max) max = childMax;
    return children;
  });
  return max;
}

function maxRevisionIdInContent(content: readonly ParagraphContent[]): number {
  let max = 0;
  for (const item of content) {
    const itemMax = maxRevisionIdInItem(item);
    if (itemMax > max) max = itemMax;
  }
  return max;
}

function maxRevisionIdInDocument(document: Document): number {
  let max = 0;
  for (const { paragraph } of paragraphsThroughTextBoxes(
    document,
    OP_STORIES.MAIN,
  )) {
    const pMax = maxRevisionIdInContent(paragraph.content);
    if (pMax > max) max = pMax;
  }
  return max;
}

// ============================================================================
// DOCUMENT STRUCTURE: PARAGRAPHS, TABLES, PAGES, BOOKMARKS, STYLES, LISTS
// ============================================================================

type ParagraphLocation = {
  paragraph: Paragraph;
  order: number;
  page: number;
  pageFormat: NumberFormat | undefined;
  sectionIndex: number;
  tableCell?: {
    table: Table;
    row: number;
    col: number;
  };
};

type BookmarkInfo = {
  name: string;
  text: string;
  startOrder: number;
  page: number;
  listNumber: string | undefined;
};

type DocumentStats = {
  totalPages: number;
  sectionPageCounts: Map<number, number>;
  wordCount: number;
  charCount: number;
  charWithSpacesCount: number;
  paragraphCount: number;
};

function hasHardPageBreak(paragraph: Paragraph): boolean {
  for (const item of paragraph.content) {
    if (item.type === "run") {
      for (const child of item.content) {
        if (child.type === "break" && child.breakType === "page") {
          return true;
        }
      }
    }
  }
  return false;
}

function buildPageLookupFromLayout(layout: Layout): {
  pageAtPmStart: (pmStart: number) =>
    | {
        page: number;
        pageFormat: NumberFormat | undefined;
        sectionIndex: number;
      }
    | undefined;
  totalPages: number;
  sectionPageCounts: Map<number, number>;
} {
  const sectionPageCounts = new Map<number, number>();
  for (const page of layout.pages) {
    const sec = page.sectionIndex ?? 0;
    sectionPageCounts.set(sec, (sectionPageCounts.get(sec) ?? 0) + 1);
  }
  const pageAtPmStart = (pmStart: number) => {
    for (const page of layout.pages) {
      for (const fragment of page.fragments) {
        if (
          fragment.pmStart !== undefined &&
          fragment.pmEnd !== undefined &&
          pmStart >= fragment.pmStart &&
          pmStart < fragment.pmEnd
        ) {
          return {
            page: page.logicalNumber,
            pageFormat: page.logicalNumberFormat,
            sectionIndex: page.sectionIndex ?? 0,
          };
        }
      }
    }
    return undefined;
  };
  return {
    pageAtPmStart,
    totalPages: Math.max(layout.pages.length, 1),
    sectionPageCounts,
  };
}

/** Build a row-major text grid for a table, expanding `gridSpan` and `vMerge`. */
function buildTableTextGrid(table: Table): (string | undefined)[][] {
  const grid: (string | undefined)[][] = [];
  for (let r = 0; r < table.rows.length; r += 1) {
    const row = table.rows[r]!;
    const gridRow: (string | undefined)[] = [];
    let col = 0;
    for (const cell of row.cells) {
      const span = Math.max(cell.formatting?.columnSpan ?? 1, 1);
      const cellText = cell.content
        .map((block) =>
          block.type === "paragraph"
            ? contentVisibleText(block.content).trim()
            : "",
        )
        .filter((t) => t.length > 0)
        .join(" ");
      for (let s = 0; s < span; s += 1) {
        gridRow[col] = s === 0 ? cellText : undefined;
        col += 1;
      }
    }
    grid.push(gridRow);
  }
  return grid;
}

function collectParagraphLocations(
  document: Document,
  layout: Layout | null | undefined,
  getParagraphPmStart: ((paraId: string) => number | undefined) | undefined,
): {
  locations: ParagraphLocation[];
  tableGrids: Map<Table, (string | undefined)[][]>;
  stats: DocumentStats;
} {
  const locations: ParagraphLocation[] = [];
  const tableGrids = new Map<Table, (string | undefined)[][]>();
  const layoutLookup =
    layout && layout.pages.length > 0 && getParagraphPmStart
      ? buildPageLookupFromLayout(layout)
      : undefined;

  let order = 0;
  let fallbackPage = 1;
  let sectionIndex = 0;
  const fallbackSectionPages = new Map<number, Set<number>>();

  const recordParagraph = (
    paragraph: Paragraph,
    tableCell?: ParagraphLocation["tableCell"],
  ): void => {
    if (paragraph.formatting?.pageBreakBefore && order > 0) {
      fallbackPage += 1;
    }
    const pmStart =
      paragraph.paraId !== undefined
        ? getParagraphPmStart?.(paragraph.paraId)
        : undefined;
    const fromLayout =
      pmStart !== undefined ? layoutLookup?.pageAtPmStart(pmStart) : undefined;
    const page = fromLayout?.page ?? fallbackPage;
    const sec = fromLayout?.sectionIndex ?? sectionIndex;
    let pagesInSec = fallbackSectionPages.get(sec);
    if (!pagesInSec) {
      pagesInSec = new Set<number>();
      fallbackSectionPages.set(sec, pagesInSec);
    }
    pagesInSec.add(page);

    locations.push({
      paragraph,
      order,
      page,
      pageFormat: fromLayout?.pageFormat,
      sectionIndex: sec,
      ...(tableCell !== undefined ? { tableCell } : {}),
    });
    order += 1;

    if (hasHardPageBreak(paragraph)) {
      fallbackPage += 1;
    }
    if (paragraph.formatting?.sectionProperties !== undefined) {
      sectionIndex += 1;
      if (
        paragraph.formatting.sectionProperties.sectionStart !== "continuous"
      ) {
        fallbackPage += 1;
      }
    }
  };

  const walkBlocks = (
    blocks: readonly BlockContent[],
    tableCell?: ParagraphLocation["tableCell"],
  ): void => {
    for (const block of blocks) {
      switch (block.type) {
        case "paragraph":
          recordParagraph(block, tableCell);
          break;
        case "table": {
          tableGrids.set(block, buildTableTextGrid(block));
          for (let r = 0; r < block.rows.length; r += 1) {
            const row = block.rows[r]!;
            let col = 0;
            for (const cell of row.cells) {
              const span = Math.max(cell.formatting?.columnSpan ?? 1, 1);
              walkBlocks(cell.content, { table: block, row: r, col });
              col += span;
            }
          }
          break;
        }
        case "sdt":
          walkBlocks(block.content, tableCell);
          break;
        case "blockCustomXml":
          walkBlocks(block.content, tableCell);
          break;
        default:
          break;
      }
    }
  };

  walkBlocks(document.package.document.content);

  // Compute document text statistics.
  let wordCount = 0;
  let charCount = 0;
  let charWithSpacesCount = 0;
  for (const loc of locations) {
    const text = contentVisibleText(loc.paragraph.content);
    charWithSpacesCount += text.length;
    const nonWs = text.replace(/\s+/gu, "");
    charCount += nonWs.length;
    const trimmed = text.trim();
    if (trimmed.length > 0) {
      wordCount += trimmed.split(/\s+/u).length;
    }
  }

  const sectionPageCounts = new Map<number, number>();
  if (layoutLookup) {
    for (const [sec, count] of layoutLookup.sectionPageCounts) {
      sectionPageCounts.set(sec, count);
    }
  } else {
    for (const [sec, pages] of fallbackSectionPages) {
      sectionPageCounts.set(sec, pages.size);
    }
  }

  return {
    locations,
    tableGrids,
    stats: {
      totalPages: layoutLookup?.totalPages ?? Math.max(fallbackPage, 1),
      sectionPageCounts,
      wordCount,
      charCount,
      charWithSpacesCount,
      paragraphCount: locations.length,
    },
  };
}

/** Compute simple list markers for numbered paragraphs (`REF \n`, `\r`, `\w`). */
function buildParagraphListMarkers(
  locations: readonly ParagraphLocation[],
  document: Document,
): Map<number, string> {
  const markers = new Map<number, string>();
  const numbering = document.package.numbering;
  if (!numbering) return markers;

  const instanceToAbstract = new Map<number, number>();
  for (const inst of numbering.instances) {
    instanceToAbstract.set(inst.numId, inst.abstractNumId);
  }
  const abstractById = new Map(
    numbering.abstractNumberings.map((abs) => [abs.abstractNumId, abs]),
  );
  const countersByNumId = new Map<number, number[]>();

  for (const loc of locations) {
    const numPr = loc.paragraph.formatting?.numPr;
    if (!numPr || numPr.numId === undefined || numPr.numId === 0) continue;
    const ilvl = numPr.ilvl ?? 0;
    const abstractId = instanceToAbstract.get(numPr.numId);
    const abs =
      abstractId !== undefined ? abstractById.get(abstractId) : undefined;
    const levelDef = abs?.levels.find((l) => l.ilvl === ilvl);
    if (
      !levelDef ||
      levelDef.numFmt === "bullet" ||
      levelDef.numFmt === "none"
    ) {
      continue;
    }

    let counters = countersByNumId.get(numPr.numId);
    if (!counters) {
      counters = [];
      countersByNumId.set(numPr.numId, counters);
    }
    const start = levelDef.start ?? 1;
    counters[ilvl] = counters[ilvl] === undefined ? start : counters[ilvl]! + 1;
    counters.splice(ilvl + 1);

    const template = levelDef.lvlText ?? `%${ilvl + 1}.`;
    const rendered = template.replace(/%([1-9])/gu, (_, digit: string) => {
      const idx = Number.parseInt(digit, 10) - 1;
      const lvl = abs?.levels.find((l) => l.ilvl === idx);
      const count = counters?.[idx] ?? lvl?.start ?? 1;
      return formatOoxmlCounter(count, lvl?.numFmt ?? "decimal");
    });
    const trimmed =
      rendered.length > 1 && rendered.endsWith(".")
        ? rendered.slice(0, -1)
        : rendered;
    markers.set(loc.order, trimmed);
  }
  return markers;
}

function collectBookmarks(
  locations: readonly ParagraphLocation[],
  listMarkers: ReadonlyMap<number, string>,
): Map<string, BookmarkInfo> {
  const bookmarks = new Map<string, BookmarkInfo>();
  const active = new Map<number, { name: string; parts: string[] }>();

  const visit = (
    items: readonly ParagraphContent[],
    loc: ParagraphLocation,
    inRemoval: boolean,
  ): void => {
    for (const item of items) {
      if (item.type === "bookmarkStart") {
        const entry = { name: item.name, parts: [] as string[] };
        active.set(item.id, entry);
        if (!bookmarks.has(item.name)) {
          bookmarks.set(item.name, {
            name: item.name,
            text: "",
            startOrder: loc.order,
            page: loc.page,
            listNumber: listMarkers.get(loc.order),
          });
        }
        continue;
      }
      if (item.type === "bookmarkEnd") {
        const closed = active.get(item.id);
        if (closed) {
          active.delete(item.id);
          const info = bookmarks.get(closed.name);
          if (info) {
            info.text = closed.parts.join("").trim();
          }
        }
        continue;
      }
      if (inRemoval || isRemoval(item)) continue;

      if (item.type === "run") {
        const text = runText(item);
        for (const entry of active.values()) {
          entry.parts.push(text);
        }
      } else if (item.type === "complexField") {
        const text = item.fieldResult.map(runText).join("");
        for (const entry of active.values()) {
          entry.parts.push(text);
        }
      } else {
        withInlineContentRewritten(item, (children) => {
          visit(children, loc, inRemoval);
          return children;
        });
      }
    }
  };

  for (const loc of locations) {
    visit(loc.paragraph.content, loc, false);
    if (active.size > 0) {
      for (const entry of active.values()) {
        if (entry.parts.length > 0) {
          entry.parts.push(" ");
        }
      }
    }
  }

  for (const entry of active.values()) {
    const info = bookmarks.get(entry.name);
    if (info && info.text.length === 0) {
      info.text = entry.parts.join("").trim();
    }
  }

  return bookmarks;
}

// ============================================================================
// STYLEREF RESOLUTION
// ============================================================================

type StyleMatchEntry = {
  order: number;
  page: number;
  text: string;
};

function buildStyleIndex(
  locations: readonly ParagraphLocation[],
  styles: StyleDefinitions | undefined,
): Map<string, StyleMatchEntry[]> {
  const index = new Map<string, StyleMatchEntry[]>();
  const paragraphStyles = styles?.styles.filter((s) => s.type === "paragraph");
  const nameById = new Map(
    paragraphStyles?.map((s) => [s.styleId, s.name]) ?? [],
  );
  const defaultId = paragraphStyles?.find((s) => s.default)?.styleId;

  const push = (key: string, entry: StyleMatchEntry): void => {
    const normalized = key.trim().toLowerCase();
    let list = index.get(normalized);
    if (!list) {
      list = [];
      index.set(normalized, list);
    }
    list.push(entry);
  };

  for (const loc of locations) {
    const styleId = loc.paragraph.formatting?.styleId ?? defaultId;
    if (!styleId) continue;
    const text = contentVisibleText(loc.paragraph.content).trim();
    if (text.length === 0) continue;
    const entry: StyleMatchEntry = {
      order: loc.order,
      page: loc.page,
      text,
    };
    push(styleId, entry);
    const name = nameById.get(styleId);
    if (name && name.toLowerCase() !== styleId.toLowerCase()) {
      push(name, entry);
    }
    // ECMA-376 §17.16.5.59: numeric argument "1".."9" aliases Heading 1..9.
    const headingMatch = /^heading\s*([1-9])$/iu.exec(name ?? styleId);
    if (headingMatch?.[1]) {
      push(headingMatch[1], entry);
    }
  }
  return index;
}

function resolveStyleRef(
  parsed: ParsedFieldInstruction,
  loc: ParagraphLocation,
  styleIndex: ReadonlyMap<string, readonly StyleMatchEntry[]>,
): string | undefined {
  if (!parsed.argument) return undefined;
  const entries = styleIndex.get(parsed.argument.trim().toLowerCase());
  if (!entries || entries.length === 0) return undefined;

  const searchFromBottom = hasSwitch(parsed, "l");
  const onSamePage = entries.filter((e) => e.page === loc.page);
  if (onSamePage.length > 0) {
    return (searchFromBottom ? onSamePage.at(-1) : onSamePage.at(0))?.text;
  }

  // Nearest preceding match, or first following match if none precedes.
  let preceding: StyleMatchEntry | undefined;
  for (const entry of entries) {
    if (entry.order <= loc.order) {
      preceding = entry;
    } else {
      break;
    }
  }
  return (preceding ?? entries.at(0))?.text;
}

// ============================================================================
// DOCUMENT PROPERTIES & DOCVARIABLE LOOKUP
// ============================================================================

function lookupDocProperty(
  name: string,
  document: Document,
  stats: DocumentStats,
  parsed: ParsedFieldInstruction,
): string | undefined {
  const props = document.package.properties;
  const lower = name.trim().toLowerCase();
  const dateFormat = parsed.switches.find((s) => s.switch === "@")?.value;

  const formatPropDate = (d: Date | undefined): string | undefined => {
    if (!d) return undefined;
    return dateFormat ? formatDate(d, dateFormat) : d.toLocaleDateString();
  };

  switch (lower) {
    case "title":
      return props?.title;
    case "subject":
      return props?.subject;
    case "author":
    case "creator":
      return props?.creator;
    case "keywords":
      return props?.keywords;
    case "comments":
    case "description":
      return props?.description;
    case "lastsavedby":
      return props?.lastModifiedBy;
    case "category":
      return props?.category;
    case "company":
      return props?.company;
    case "manager":
      return props?.manager;
    case "template":
      return props?.template;
    case "revisionnumber":
      return props?.revision !== undefined ? String(props.revision) : undefined;
    case "createtime":
      return formatPropDate(props?.created);
    case "lastsavedtime":
      return formatPropDate(props?.modified);
    case "pages":
      return String(stats.totalPages);
    case "words":
      return String(stats.wordCount);
    case "characters":
      return String(stats.charCount);
    case "characterswithspaces":
      return String(stats.charWithSpacesCount);
    case "paragraphs":
      return String(stats.paragraphCount);
    default: {
      if (props?.custom) {
        for (const [key, value] of Object.entries(props.custom)) {
          if (key.toLowerCase() === lower) return value;
        }
      }
      return undefined;
    }
  }
}

function lookupDocVariable(
  name: string,
  document: Document,
): string | undefined {
  const vars = document.package.settings?.docVars;
  if (!vars) return undefined;
  const exact = vars[name];
  if (exact !== undefined) return exact;
  const lower = name.trim().toLowerCase();
  for (const [key, value] of Object.entries(vars)) {
    if (key.toLowerCase() === lower) return value;
  }
  return undefined;
}

// ============================================================================
// NESTED FIELD CODE EXPANSION
// ============================================================================

function hasSwitch(parsed: ParsedFieldInstruction, name: string): boolean {
  const normalized = name.toLowerCase();
  if (parsed.switches.some((s) => s.switch.toLowerCase() === normalized)) {
    return true;
  }
  return new RegExp(`\\\\${normalized}\\b`, "iu").test(parsed.raw);
}

/**
 * Expand nested fields inside a `ComplexField`'s `fieldCode` runs by
 * recursively evaluating each nested instruction and substituting its result.
 */
function expandComplexFieldInstruction(
  field: ComplexField,
  evalNested: (instruction: string, depth: number) => string | undefined,
  depth: number,
): string {
  if (depth > MAX_NESTED_FIELD_DEPTH) return field.instruction;

  let hasNested = false;
  for (const run of field.fieldCode) {
    for (const part of run.content) {
      if (part.type === "fieldChar") {
        hasNested = true;
        break;
      }
    }
    if (hasNested) break;
  }
  if (!hasNested) return field.instruction;

  let out = "";
  let nestDepth = 0;
  let inNestedCode = false;
  let nestedInstr = "";
  let nestedCachedResult = "";

  for (const run of field.fieldCode) {
    for (const part of run.content) {
      if (part.type === "fieldChar") {
        if (part.charType === "begin") {
          if (nestDepth === 0) {
            inNestedCode = true;
            nestedInstr = "";
            nestedCachedResult = "";
          } else if (inNestedCode) {
            nestedInstr += " ";
          }
          nestDepth += 1;
        } else if (part.charType === "separate") {
          if (nestDepth === 1) {
            inNestedCode = false;
          }
        } else if (part.charType === "end") {
          nestDepth = Math.max(0, nestDepth - 1);
          if (nestDepth === 0) {
            const evaluated = evalNested(nestedInstr, depth + 1);
            out += evaluated ?? nestedCachedResult;
          }
        }
        continue;
      }
      if (nestDepth === 0) {
        if (part.type === "instrText" || part.type === "text") {
          out += part.text;
        }
      } else if (inNestedCode) {
        if (part.type === "instrText" || part.type === "text") {
          nestedInstr += part.text;
        }
      } else if (part.type === "text") {
        nestedCachedResult += part.text;
      }
    }
  }
  return out;
}

// ============================================================================
// SINGLE-FIELD EVALUATION
// ============================================================================

type EvalEnv = {
  document: Document;
  stats: DocumentStats;
  bookmarks: ReadonlyMap<string, BookmarkInfo>;
  bookmarkTextMap: ReadonlyMap<string, string>;
  styleIndex: ReadonlyMap<string, readonly StyleMatchEntry[]>;
  tableGrids: ReadonlyMap<Table, (string | undefined)[][]>;
  seqCounters: Map<string, number>;
  now: Date;
};

function lookupBookmark(
  name: string | undefined,
  bookmarks: ReadonlyMap<string, BookmarkInfo>,
): BookmarkInfo | undefined {
  if (!name) return undefined;
  const exact = bookmarks.get(name);
  if (exact) return exact;
  const lower = name.toLowerCase();
  for (const [key, info] of bookmarks) {
    if (key.toLowerCase() === lower) return info;
  }
  return undefined;
}

function evaluateInstructionForUpdate(
  rawInstruction: string,
  loc: ParagraphLocation,
  language: string | undefined,
  env: EvalEnv,
): string | undefined {
  const trimmed = rawInstruction.trim();
  if (trimmed.length === 0) return undefined;

  // Formula field: starts with `=`
  if (trimmed.startsWith("=")) {
    const tableCtx: TableCellContext | undefined =
      loc.tableCell !== undefined
        ? {
            grid: env.tableGrids.get(loc.tableCell.table) ?? [],
            row: loc.tableCell.row,
            col: loc.tableCell.col,
          }
        : undefined;
    return evaluateFormulaExpression(trimmed.slice(1), {
      bookmarkText: env.bookmarkTextMap,
      ...(tableCtx !== undefined ? { table: tableCtx } : {}),
    });
  }

  // `COMPARE` field (ECMA-376 §17.16.5.14)
  const compareMatch = /^COMPARE\s+(?<body>[\s\S]+)$/iu.exec(trimmed);
  if (compareMatch?.groups?.["body"] !== undefined) {
    return evaluateCompareField(compareMatch.groups["body"]);
  }

  // `IF` field (ECMA-376 §17.16.5.25)
  const ifMatch = /^IF\s+(?<body>[\s\S]+)$/iu.exec(trimmed);
  if (ifMatch?.groups?.["body"] !== undefined) {
    return evaluateIfField(ifMatch.groups["body"]);
  }

  const parsed = parseFieldInstruction(trimmed);
  const textFormat = getFormatSwitch(parsed);

  switch (parsed.type) {
    case "PAGE":
      return computePageNumber(loc.page, parsed, loc.pageFormat);

    case "NUMPAGES":
      return computePageNumber(env.stats.totalPages, parsed);

    case "SECTIONPAGES": {
      const count = env.stats.sectionPageCounts.get(loc.sectionIndex);
      return count === undefined ? undefined : computePageNumber(count, parsed);
    }

    case "SECTION":
      return computePageNumber(loc.sectionIndex + 1, parsed);

    case "NUMWORDS":
      return computePageNumber(env.stats.wordCount, parsed);

    case "NUMCHARS":
      return computePageNumber(env.stats.charCount, parsed);

    case "DATE": {
      const fmt = parsed.switches.find((s) => s.switch === "@")?.value;
      return fmt ? formatDate(env.now, fmt) : env.now.toLocaleDateString();
    }

    case "TIME": {
      const fmt = parsed.switches.find((s) => s.switch === "@")?.value;
      return fmt ? formatDate(env.now, fmt) : env.now.toLocaleTimeString();
    }

    case "CREATEDATE": {
      const created = env.document.package.properties?.created;
      if (!created) return undefined;
      const fmt = parsed.switches.find((s) => s.switch === "@")?.value;
      return fmt ? formatDate(created, fmt) : created.toLocaleDateString();
    }

    case "SAVEDATE": {
      const modified = env.document.package.properties?.modified;
      if (!modified) return undefined;
      const fmt = parsed.switches.find((s) => s.switch === "@")?.value;
      return fmt ? formatDate(modified, fmt) : modified.toLocaleDateString();
    }

    case "PAGEREF": {
      const target = lookupBookmark(parsed.argument, env.bookmarks);
      if (!target) return undefined;
      if (hasSwitch(parsed, "p")) {
        if (target.page === loc.page) {
          return formatRelativePosition({
            language,
            relation: target.startOrder <= loc.order ? "above" : "below",
          });
        }
        return formatRelativePosition({
          language,
          relation: "onPage",
          formattedPage: computePageNumber(target.page, parsed),
        });
      }
      return computePageNumber(target.page, parsed);
    }

    case "REF": {
      const target = lookupBookmark(parsed.argument, env.bookmarks);
      if (!target) return undefined;
      let result: string;
      if (
        hasSwitch(parsed, "n") ||
        hasSwitch(parsed, "r") ||
        hasSwitch(parsed, "w")
      ) {
        if (target.listNumber === undefined) return undefined;
        result = target.listNumber;
      } else {
        result = target.text;
      }
      if (hasSwitch(parsed, "p")) {
        const rel = formatRelativePosition({
          language,
          relation: target.startOrder <= loc.order ? "above" : "below",
        });
        result = result.length > 0 ? `${result} ${rel}` : rel;
      }
      return applyTextFormatSwitch(result, textFormat);
    }

    case "SEQ": {
      const id = (parsed.argument ?? "").trim().toLowerCase();
      const resetVal = parsed.switches.find(
        (s) => s.switch.toLowerCase() === "r",
      )?.value;
      const repeat = hasSwitch(parsed, "c");
      const hidden = hasSwitch(parsed, "h");

      let value: number;
      if (resetVal !== undefined) {
        const parsedReset = Number.parseInt(resetVal, 10);
        value = Number.isNaN(parsedReset) ? 1 : parsedReset;
      } else if (repeat) {
        value = env.seqCounters.get(id) ?? 0;
      } else {
        value = (env.seqCounters.get(id) ?? 0) + 1;
      }
      env.seqCounters.set(id, value);
      if (hidden) return "";
      return computePageNumber(value, parsed);
    }

    case "STYLEREF": {
      const matched = resolveStyleRef(parsed, loc, env.styleIndex);
      return matched === undefined
        ? undefined
        : applyTextFormatSwitch(matched, textFormat);
    }

    case "DOCPROPERTY": {
      if (!parsed.argument) return undefined;
      const value = lookupDocProperty(
        parsed.argument,
        env.document,
        env.stats,
        parsed,
      );
      return value === undefined
        ? undefined
        : applyTextFormatSwitch(value, textFormat);
    }

    case "DOCVARIABLE": {
      if (!parsed.argument) return undefined;
      const value = lookupDocVariable(parsed.argument, env.document);
      return value === undefined
        ? undefined
        : applyTextFormatSwitch(value, textFormat);
    }

    case "TITLE":
    case "SUBJECT":
    case "AUTHOR":
    case "KEYWORDS":
    case "COMMENTS":
    case "REVNUM":
    case "TEMPLATE": {
      const propName =
        parsed.type === "REVNUM" ? "RevisionNumber" : parsed.type;
      const value = lookupDocProperty(
        propName,
        env.document,
        env.stats,
        parsed,
      );
      return value === undefined
        ? undefined
        : applyTextFormatSwitch(value, textFormat);
    }

    default:
      return undefined;
  }
}

// ============================================================================
// PUBLIC PLANNER: `updateFieldOps`
// ============================================================================

export type UpdateFieldOpsOptions = {
  document: Document;
  layout?: Layout | null;
  getParagraphPmStart?: (paraId: string) => number | undefined;
  now?: Date;
  editingMode?: "editing" | "suggesting";
  author?: string;
};

/**
 * Compute the canonical `ReplaceInlineOp[]` that bring every unlocked,
 * supported field in the main story up to date.
 *
 * Returns an empty array when document protection blocks updates or when every
 * field already shows its recomputed result.
 */
export function updateFieldOps({
  document,
  layout,
  getParagraphPmStart,
  now = new Date(),
  editingMode = "editing",
  author = "Author",
}: UpdateFieldOpsOptions): ReplaceInlineOp[] {
  if (isFieldUpdateBlocked(document)) {
    return [];
  }

  const tracked = isFieldUpdateTracked(document, editingMode);
  const dateIso = now.toISOString();
  const styles = document.package.styles;

  // Compute target display texts over up to MAX_UPDATE_PASSES passes so
  // chained dependencies (e.g. SEQ -> bookmarked caption -> REF, or table cell
  // -> =SUM(ABOVE) -> dependent formula) converge cleanly.
  const latestTextByField = new WeakMap<Field, string>();
  let workingDocument = document;

  for (let pass = 0; pass < MAX_UPDATE_PASSES; pass += 1) {
    const { locations, tableGrids, stats } = collectParagraphLocations(
      workingDocument,
      layout,
      getParagraphPmStart,
    );
    const listMarkers = buildParagraphListMarkers(locations, workingDocument);
    const bookmarks = collectBookmarks(locations, listMarkers);
    const bookmarkTextMap = new Map<string, string>();
    for (const [name, info] of bookmarks) {
      bookmarkTextMap.set(name, info.text);
    }
    const styleIndex = buildStyleIndex(locations, styles);
    const seqCounters = new Map<string, number>();

    const env: EvalEnv = {
      document: workingDocument,
      stats,
      bookmarks,
      bookmarkTextMap,
      styleIndex,
      tableGrids,
      seqCounters,
      now,
    };

    let passChanged = false;
    const origByParaId = new Map<string, Paragraph>();
    for (const { paragraph } of paragraphsThroughTextBoxes(
      document,
      OP_STORIES.MAIN,
    )) {
      if (paragraph.paraId !== undefined) {
        origByParaId.set(paragraph.paraId, paragraph);
      }
    }

    const evaluateParagraphFields = (
      origItems: readonly ParagraphContent[],
      workItems: ParagraphContent[],
      loc: ParagraphLocation,
      removed: boolean,
    ): ParagraphContent[] => {
      let changed = false;
      const out = workItems.map((item, idx) => {
        const origItem = origItems[idx];
        if (isField(item)) {
          if (removed || item.fldLock === true) return item;
          const language = resolveFieldLanguage(item, loc.paragraph, styles);
          const expandedInstruction =
            item.type === "complexField"
              ? expandComplexFieldInstruction(
                  item,
                  (nestedInstr) =>
                    evaluateInstructionForUpdate(
                      nestedInstr,
                      loc,
                      language,
                      env,
                    ),
                  0,
                )
              : item.instruction;
          const computed = evaluateInstructionForUpdate(
            expandedInstruction,
            loc,
            language,
            env,
          );
          if (computed === undefined) return item;
          const origField = origItem && isField(origItem) ? origItem : item;
          latestTextByField.set(origField, computed);
          if (displayTextOf(item) === computed) return item;
          changed = true;
          passChanged = true;
          return withDisplayText(item, computed);
        }
        const next = withInlineContentRewritten(item, (children) => {
          const origChildren: ParagraphContent[] = [];
          if (origItem) {
            withInlineContentRewritten(origItem, (oc) => {
              origChildren.push(...oc);
              return oc;
            });
          }
          return evaluateParagraphFields(
            origChildren.length === children.length ? origChildren : children,
            children,
            loc,
            removed || isRemoval(item),
          );
        });
        if (next !== item) changed = true;
        return next;
      });
      return changed ? out : workItems;
    };

    // Build an updated shallow clone of paragraph contents for the next pass.
    const updatedParagraphMap = new Map<Paragraph, ParagraphContent[]>();
    for (const loc of locations) {
      const origPara =
        (loc.paragraph.paraId !== undefined
          ? origByParaId.get(loc.paragraph.paraId)
          : undefined) ?? loc.paragraph;
      const nextContent = evaluateParagraphFields(
        origPara.content,
        loc.paragraph.content,
        loc,
        false,
      );
      if (nextContent !== loc.paragraph.content) {
        updatedParagraphMap.set(loc.paragraph, nextContent);
      }
    }

    if (!passChanged) break;

    // Produce a lightweight next-pass document with updated paragraph content.
    const cloneBlocks = (blocks: readonly BlockContent[]): BlockContent[] =>
      blocks.map((block) => {
        if (block.type === "paragraph") {
          const next = updatedParagraphMap.get(block);
          return next ? { ...block, content: next } : block;
        }
        if (block.type === "table") {
          return {
            ...block,
            rows: block.rows.map((row) => ({
              ...row,
              cells: row.cells.map((cell) => ({
                ...cell,
                content: cloneBlocks(cell.content),
              })),
            })),
          };
        }
        if (block.type === "sdt") {
          return { ...block, content: cloneBlocks(block.content) };
        }
        if (block.type === "blockCustomXml") {
          return { ...block, content: cloneBlocks(block.content) };
        }
        return block;
      });

    const nextDoc: Document = {
      ...document,
      package: {
        ...document.package,
        document: {
          ...document.package.document,
          content: cloneBlocks(workingDocument.package.document.content),
        },
      },
    };
    workingDocument = nextDoc;
  }

  // Emit ReplaceInlineOps against the original document.
  let nextRevId = maxRevisionIdInDocument(document) + 1;
  const allocateInfo = (): TrackedChangeInfo => ({
    id: nextRevId++,
    author,
    date: dateIso,
  });

  const rewriteContent = <Item extends ParagraphContent>(
    content: Item[],
    inRemoval: boolean,
    inOwnInsertion: boolean,
  ): Item[] => {
    let changed = false;
    const out: ParagraphContent[] = [];

    for (const item of content) {
      if (isField(item)) {
        const nextText = inRemoval ? undefined : latestTextByField.get(item);
        if (
          nextText === undefined ||
          item.fldLock === true ||
          displayTextOf(item) === nextText
        ) {
          out.push(item);
          continue;
        }
        changed = true;
        const updated = withDisplayText(item, nextText);
        if (tracked && !inOwnInsertion) {
          const del: TrackedRunChange = {
            type: "deletion",
            info: allocateInfo(),
            content: [item],
          };
          const ins: TrackedRunChange = {
            type: "insertion",
            info: allocateInfo(),
            content: [updated],
          };
          out.push(del, ins);
        } else {
          out.push(updated);
        }
        continue;
      }

      const childInOwnInsertion =
        inOwnInsertion ||
        (item.type === "insertion" && item.info.author === author);
      const next = withInlineContentRewritten(item, (children) =>
        rewriteContent(
          children,
          inRemoval || isRemoval(item),
          childInOwnInsertion,
        ),
      );
      if (next !== item) changed = true;
      out.push(next);
    }

    // SAFETY: Every inline container visited by `withInlineContentRewritten`
    // holds `ParagraphContent` or `TrackedRunContent`, both of which include
    // `TrackedRunChange` (`deletion` / `insertion`).
    return changed ? (out as Item[]) : content;
  };

  const ops: ReplaceInlineOp[] = [];
  for (const { paragraph } of paragraphsThroughTextBoxes(
    document,
    OP_STORIES.MAIN,
  )) {
    const nextContent = rewriteContent(paragraph.content, false, false);
    if (nextContent === paragraph.content) continue;
    if (paragraph.paraId === undefined) {
      panic("A canonical paragraph holding a field has no paraId.");
    }
    ops.push({
      type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
      story: OP_STORIES.MAIN,
      blockId: paragraph.paraId,
      expected: paragraph.content,
      content: nextContent,
    });
  }

  return ops;
}
