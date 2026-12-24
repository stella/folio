import { panic } from "better-result";

import {
  gridSpanInColumns,
  MAX_TABLE_GRID_COLUMNS,
} from "@stll/docx-core/model";
import {
  DOCUMENT_OP_TYPES,
  freshLeasedIds,
  ID_LEASE_KINDS,
  type IdLease,
  OP_STORIES,
  paragraphsThroughTextBoxes,
  type ReplaceInlineOp,
  sharedSpaceTaken,
} from "@stll/docx-core/ops";

import {
  computePageNumber,
  formatDate,
  getFormatSwitch,
  type ParsedFieldInstruction,
  parseFieldInstruction,
} from "../docx/fieldParser";
import { cloneParagraphWithPropertySource } from "../docx/paragraphPropertySource";
import {
  withDirectRunsRewritten,
  withInlineContentRewritten,
  withRunTextBoxBlocksRewritten,
} from "../docx/paragraphTraversal";
import {
  evaluateCompareField,
  evaluateFormulaExpression,
  evaluateIfField,
  type TableCellContext,
} from "../fields/expressionEvaluator";
import { type FieldClock, localeDate, localeTime } from "../fields/fieldClock";
import { bookmarksReadBy, expandFieldCode } from "../fields/fieldReads";
import {
  type BookmarkedText,
  type BookmarkedTextBuilder,
  bookmarkKey,
  bookmarksReadingThemselves,
  createBookmarkedText,
  parseReference,
  referenceText,
} from "../fields/referenceText";
import { formatRelativePosition } from "../fields/relativePositionLabels";
import { applyTextFormatSwitch } from "../fields/textFormatSwitch";
import { sectionStartAdvanceOf } from "../layout-engine/section-breaks";
import type { Layout } from "../layout-engine/types";
import { HYPHEN_TEXT_CARRIERS } from "../prosemirror/conversion/hyphenTextCarriers";
import type { NumberedReference } from "../prosemirror/numberedRefFields";
import {
  createStyleEngine,
  type StyleEngine,
} from "../style-engine/styleEngine";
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

const isField = (item: ParagraphContent): item is Field =>
  item.type === "simpleField" || item.type === "complexField";

const isRemoval = (item: ParagraphContent): boolean =>
  item.type === "deletion" || item.type === "moveFrom";

/**
 * `content` with `rewrite` applied to the blocks of each text box drawn in it,
 * or `content` itself when that changes nothing. A removed box is left as it
 * is, and so is one in a field result, which updating the field replaces.
 */
const withTextBoxesRewritten = <Item extends ParagraphContent>(
  content: Item[],
  rewrite: (blocks: BlockContent[]) => BlockContent[],
): Item[] => {
  let changed = false;
  const next = content.map((item): Item => {
    if (isField(item) || isRemoval(item)) return item;
    const rewritten = withInlineContentRewritten(
      withDirectRunsRewritten(item, (run) =>
        withRunTextBoxBlocksRewritten(run, rewrite),
      ),
      (children) => withTextBoxesRewritten(children, rewrite),
    );
    changed ||= rewritten !== item;
    return rewritten;
  });
  return changed ? next : content;
};

/** The blocks of each text box in a paragraph whose fields are updated. */
const updatedTextBoxes = (paragraph: Paragraph): BlockContent[][] => {
  const boxes: BlockContent[][] = [];
  withTextBoxesRewritten(paragraph.content, (blocks) => {
    boxes.push(blocks);
    return blocks;
  });
  return boxes;
};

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

type RunReader = (run: Run) => string;

const contentText = (
  content: readonly ParagraphContent[],
  read: RunReader,
): string => content.map((item) => itemText(item, read)).join("");

const itemText = (item: ParagraphContent, read: RunReader): string => {
  if (item.type === "run") return read(item);
  if (isRemoval(item)) return "";
  if (item.type === "complexField") return item.fieldResult.map(read).join("");
  const parts: string[] = [];
  withInlineContentRewritten(item, (children) => {
    parts.push(contentText(children, read));
    return children;
  });
  return parts.join("");
};

/** The text of a run in a range a reference repeats, hyphens included. */
const repeatedRunText = (run: Run): string =>
  run.content
    .map((child) => {
      switch (child.type) {
        case "text":
          return child.text;
        case "tab":
          return "\t";
        case "softHyphen":
        case "noBreakHyphen":
          return HYPHEN_TEXT_CARRIERS[child.type];
        default:
          return "";
      }
    })
    .join("");

const contentVisibleText = (content: readonly ParagraphContent[]): string =>
  contentText(content, runText);

const fieldText = (field: Field, read: RunReader): string =>
  field.type === "simpleField"
    ? contentText(field.content, read)
    : field.fieldResult.map(read).join("");

const displayTextOf = (field: Field): string => fieldText(field, runText);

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
    const fromStyle = extractLang(style?.rPr);
    if (fromStyle) return fromStyle;
  }

  return extractLang(styles?.docDefaults?.rPr);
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
// DOCUMENT STRUCTURE: PARAGRAPHS, TABLES, PAGES, BOOKMARKS, STYLES, LISTS
// ============================================================================

type ParagraphLocation = {
  paragraph: Paragraph;
  /** A paragraph in a text box has the order of the paragraph drawing it. */
  order: number;
  inTextBox: boolean;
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
  /**
   * All the text it covers, for a formula that reads it as a number; none
   * when that text reads the bookmark itself.
   */
  text: string | undefined;
  startOrder: number;
  inTextBox: boolean;
  page: number;
  pageFormat: NumberFormat | undefined;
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

type RecordParagraph = (
  paragraph: Paragraph,
  tableCell: ParagraphLocation["tableCell"],
) => void;

type WalkBlocksOptions = {
  blocks: readonly BlockContent[];
  record: RecordParagraph;
  tableCell?: ParagraphLocation["tableCell"];
  /** Takes the text of the cell the blocks stand in. */
  cellText?: string[] | undefined;
};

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

  const placeInLayout = ({ paraId }: Paragraph) => {
    const pmStart =
      paraId === undefined ? undefined : getParagraphPmStart?.(paraId);
    return pmStart === undefined
      ? undefined
      : layoutLookup?.pageAtPmStart(pmStart);
  };

  const recordParagraph: RecordParagraph = (paragraph, tableCell) => {
    if (paragraph.formatting?.pageBreakBefore && order > 0) {
      fallbackPage += 1;
    }
    const fromLayout = placeInLayout(paragraph);
    const page = fromLayout?.page ?? fallbackPage;
    const sec = fromLayout?.sectionIndex ?? sectionIndex;
    let pagesInSec = fallbackSectionPages.get(sec);
    if (!pagesInSec) {
      pagesInSec = new Set<number>();
      fallbackSectionPages.set(sec, pagesInSec);
    }
    pagesInSec.add(page);

    const location: ParagraphLocation = {
      paragraph,
      order,
      inTextBox: false,
      page,
      pageFormat: fromLayout?.pageFormat,
      sectionIndex: sec,
      ...(tableCell !== undefined ? { tableCell } : {}),
    };
    locations.push(location);
    recordTextBoxes(location);
    order += 1;

    if (hasHardPageBreak(paragraph)) {
      fallbackPage += 1;
    }
    if (paragraph.sectionProperties !== undefined) {
      sectionIndex += 1;
      if (
        sectionStartAdvanceOf(paragraph.sectionProperties.sectionStart) ===
        "page"
      ) {
        fallbackPage += 1;
      }
    }
  };

  /** A text box is read after the paragraph drawing it, as the page does. */
  const recordTextBoxes = (host: ParagraphLocation): void => {
    for (const blocks of updatedTextBoxes(host.paragraph)) {
      walkBlocks({
        blocks,
        record: (paragraph, tableCell) => {
          const {
            page,
            pageFormat,
            sectionIndex: section,
          } = placeInLayout(paragraph) ?? host;
          const location: ParagraphLocation = {
            paragraph,
            order: host.order,
            inTextBox: true,
            page,
            pageFormat,
            sectionIndex: section,
            ...(tableCell !== undefined ? { tableCell } : {}),
          };
          locations.push(location);
          recordTextBoxes(location);
        },
      });
    }
  };

  const walkBlocks = ({
    blocks,
    record,
    tableCell,
    cellText,
  }: WalkBlocksOptions): void => {
    for (const block of blocks) {
      switch (block.type) {
        case "paragraph":
          record(block, tableCell);
          if (cellText) {
            const text = contentVisibleText(block.content).trim();
            if (text) cellText.push(text);
          }
          break;
        case "table": {
          const grid: (string | undefined)[][] = [];
          for (const [r, row] of block.rows.entries()) {
            const gridRow: (string | undefined)[] = [];
            let col = row.formatting?.gridBefore ?? 0;
            for (const cell of row.cells) {
              // Wrappers share their cell's value. A nested table owns a new grid.
              const parts: string[] = [];
              walkBlocks({
                blocks: cell.content,
                record,
                tableCell: { table: block, row: r, col },
                cellText: parts,
              });
              if (col < MAX_TABLE_GRID_COLUMNS) gridRow[col] = parts.join(" ");
              col += Math.max(gridSpanInColumns(cell.formatting?.gridSpan), 1);
            }
            grid.push(gridRow);
          }
          tableGrids.set(block, grid);
          break;
        }
        case "blockSdt":
        case "blockCustomXml":
          walkBlocks({ blocks: block.content, record, tableCell, cellText });
          break;
        default:
          break;
      }
    }
  };

  walkBlocks({
    blocks: document.package.document.content,
    record: recordParagraph,
  });

  // The statistics count the main story without its text boxes.
  const ownLocations = locations.filter(({ inTextBox }) => !inTextBox);
  let wordCount = 0;
  let charCount = 0;
  let charWithSpacesCount = 0;
  for (const loc of ownLocations) {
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
      paragraphCount: ownLocations.length,
    },
  };
}

type OpenBookmark = {
  id: number;
  info: BookmarkInfo;
  text: BookmarkedTextBuilder;
  /** The text of the paragraph it starts in, unless it starts between blocks. */
  paragraph: BookmarkedTextBuilder | undefined;
  /** The cell or story it starts in, as a count of cell and table edges. */
  place: number;
  closed: boolean;
};

/** Whether a run is hidden, by itself or by a style it takes. */
const isHiddenRun = (
  { formatting }: Run,
  paragraph: Paragraph,
  styles: StyleEngine,
): boolean =>
  formatting?.hidden ??
  styles.getRunStyleOwnProperties(formatting?.styleId)?.hidden ??
  styles.resolveParagraphStyle(paragraph.formatting?.styleId).runFormatting
    ?.hidden ??
  false;

type CollectedBookmarks = {
  bookmarks: Map<string, BookmarkInfo>;
  /** The text a REF field repeats, for each bookmark that has one. */
  referenceTexts: Map<string, string>;
};

/**
 * The bookmarks of the main story and of the text boxes in it: the first of
 * each name, by `bookmarkKey`. A text box is a story of its own, so a range
 * neither enters nor leaves one.
 */
function collectBookmarks(
  { package: { document, styles } }: Document,
  locations: readonly ParagraphLocation[],
): CollectedBookmarks {
  const styleEngine = createStyleEngine(styles);
  const locationOf = new Map(
    locations.map((location) => [location.paragraph, location]),
  );
  const starts: OpenBookmark[] = [];
  /** Ids whose end stands where it closes no range. */
  const strayEnds = new Set<number>();

  const visitStory = (
    story: readonly BlockContent[],
    outer: ParagraphLocation | undefined,
  ): void => {
    const active = new Map<number, OpenBookmark>();
    let place = 0;
    /** The text of the paragraph being read. */
    let whole = createBookmarkedText();

    const start = (
      { id, name }: { id: number; name: string },
      loc: ParagraphLocation,
      paragraph?: BookmarkedTextBuilder,
    ): void => {
      const entry: OpenBookmark = {
        id,
        info: {
          name,
          text: undefined,
          startOrder: loc.order,
          inTextBox: loc.inTextBox,
          page: loc.page,
          pageFormat: loc.pageFormat,
        },
        text: createBookmarkedText(),
        paragraph,
        place,
        closed: false,
      };
      if (active.has(id)) strayEnds.add(id);
      starts.push(entry);
      active.set(id, entry);
    };
    const end = (id: number): void => {
      const entry = active.get(id);
      if (!entry) {
        strayEnds.add(id);
        return;
      }
      active.delete(id);
      entry.closed = true;
      if (entry.place !== place) entry.text.addUnrepeatable();
    };
    const addText = (text: string): void => {
      whole.addText(text);
      for (const entry of active.values()) entry.text.addText(text);
    };
    const addField = (field: Field, { paragraph }: ParagraphLocation): void => {
      const reads = bookmarksReadBy({
        instruction: field.instruction,
        code: field.type === "complexField" ? field.fieldCode : [],
        locked: field.fldLock === true,
      });
      const result = fieldText(field, (run) =>
        isHiddenRun(run, paragraph, styleEngine) ? "" : repeatedRunText(run),
      );
      whole.addField(reads, result);
      for (const entry of active.values()) entry.text.addField(reads, result);
    };
    const addUnrepeatable = (): void => {
      whole.addUnrepeatable();
      for (const entry of active.values()) entry.text.addUnrepeatable();
    };

    const visitRun = (run: Run, loc: ParagraphLocation): void => {
      const hidden = isHiddenRun(run, loc.paragraph, styleEngine);
      for (const child of run.content) {
        if (child.type === "shape" && child.shape.textBody) {
          visitStory(child.shape.textBody.content, loc);
        }
        if (hidden) continue;
        switch (child.type) {
          case "text":
            addText(child.text);
            break;
          case "tab":
            addText("\t");
            break;
          case "softHyphen":
          case "noBreakHyphen":
            addText(HYPHEN_TEXT_CARRIERS[child.type]);
            break;
          case "renderedPageBreak":
          case "footnoteRef":
          case "endnoteRef":
            break;
          default:
            addUnrepeatable();
        }
      }
    };

    const visitInline = (
      items: readonly ParagraphContent[],
      loc: ParagraphLocation,
      removed: boolean,
    ): void => {
      for (const item of items) {
        switch (item.type) {
          case "bookmarkStart":
            start(item, loc, whole);
            break;
          case "bookmarkEnd":
            end(item.id);
            break;
          case "simpleField":
            // The editor holds a field whole: a range ending in one is open.
            for (const child of item.content) {
              if (child.type === "bookmarkEnd") strayEnds.add(child.id);
            }
            if (!removed) addField(item, loc);
            break;
          case "complexField":
            if (!removed) addField(item, loc);
            break;
          case "run":
            if (!removed) visitRun(item, loc);
            break;
          case "mathEquation":
          case "preservedInline":
            if (!removed) addUnrepeatable();
            break;
          default:
            withInlineContentRewritten(item, (children) => {
              visitInline(children, loc, removed || isRemoval(item));
              return children;
            });
        }
      }
    };

    const visitParagraph = (paragraph: Paragraph): void => {
      // An update skips a removed box and one in a field result. Bookmarks in
      // it take the place of the paragraph drawing the box.
      const loc =
        locationOf.get(paragraph) ??
        (outer && { ...outer, paragraph, inTextBox: true });
      if (!loc) return;
      whole = createBookmarkedText();
      for (const entry of pendingStarts.splice(0)) start(entry, loc);
      visitInline(paragraph.content, loc, false);
      for (const entry of active.values()) entry.text.endParagraph();
    };

    // A start between blocks takes its place from the paragraph after it.
    const pendingStarts: { id: number; name: string }[] = [];
    const visitBlocks = (blocks: readonly BlockContent[]): void => {
      for (const block of blocks) {
        switch (block.type) {
          case "paragraph":
            visitParagraph(block);
            break;
          case "table":
            addUnrepeatable();
            place += 1;
            for (const { marker } of block.bookmarks ?? []) {
              if (marker.type === "bookmarkEnd") strayEnds.add(marker.id);
            }
            for (const row of block.rows) {
              for (const { marker } of row.bookmarks ?? []) {
                if (marker.type === "bookmarkEnd") strayEnds.add(marker.id);
              }
              for (const cell of row.cells) {
                visitBlocks(cell.content);
                place += 1;
              }
            }
            break;
          case "blockSdt":
          case "blockCustomXml":
            visitBlocks(block.content);
            break;
          case "bookmarkStart":
            pendingStarts.push(block);
            break;
          case "bookmarkEnd":
            end(block.id);
            break;
          case "preservedBlock":
            addUnrepeatable();
            break;
          default:
            break;
        }
      }
    };
    visitBlocks(story);
  };
  visitStory(document.content, undefined);

  const bookmarks = new Map<string, BookmarkInfo>();
  const texts: [name: string, text: BookmarkedText][] = [];
  const repeatable = new Set<string>();
  for (const entry of starts) {
    const { id, info, text, paragraph, closed } = entry;
    const key = bookmarkKey(info.name);
    if (bookmarks.has(key)) continue;
    bookmarks.set(key, info);
    // A start no end answers is kept as a bookmark of its whole paragraph.
    const covered = closed || strayEnds.has(id) ? text : paragraph;
    if (!covered) continue;
    const finished = covered.finish();
    info.text = finished.joined;
    texts.push([info.name, finished]);
    if (closed || covered === paragraph) repeatable.add(key);
  }
  const readingThemselves = bookmarksReadingThemselves(texts);
  for (const key of readingThemselves) {
    const info = bookmarks.get(key);
    if (info) info.text = undefined;
  }
  const referenceTexts = new Map<string, string>();
  for (const [name, { reference }] of texts) {
    const key = bookmarkKey(name);
    if (reference === undefined) continue;
    if (!repeatable.has(key) || readingThemselves.has(key)) continue;
    referenceTexts.set(name, reference);
  }
  return { bookmarks, referenceTexts };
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
    // A style reference reads the text of the main story.
    if (loc.inTextBox) continue;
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
  { document, stats, clock }: EvalEnv,
  parsed: ParsedFieldInstruction,
): string | undefined {
  const props = document.package.properties;
  const lower = name.trim().toLowerCase();
  const dateFormat = parsed.switches.find((s) => s.switch === "@")?.value;

  const formatPropDate = (d: Date | undefined): string | undefined => {
    if (!d) return undefined;
    const observed = { ...clock, instant: d };
    return dateFormat ? formatDate(observed, dateFormat) : localeDate(observed);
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
  if (Object.hasOwn(vars, name)) return vars[name];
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

// ============================================================================
// SINGLE-FIELD EVALUATION
// ============================================================================

type EvalEnv = {
  document: Document;
  stats: DocumentStats;
  bookmarks: ReadonlyMap<string, BookmarkInfo>;
  bookmarkTextMap: ReadonlyMap<string, string>;
  referenceTexts: ReadonlyMap<string, string>;
  styleIndex: ReadonlyMap<string, readonly StyleMatchEntry[]>;
  tableGrids: ReadonlyMap<Table, (string | undefined)[][]>;
  seqCounters: Map<string, number>;
  clock: FieldClock;
};

function lookupBookmark(
  name: string | undefined,
  bookmarks: ReadonlyMap<string, BookmarkInfo>,
): BookmarkInfo | undefined {
  return name ? bookmarks.get(bookmarkKey(name)) : undefined;
}

type UpdatedReferenceOptions = {
  instruction: string;
  loc: ParagraphLocation;
  language: string | undefined;
  /** The number the reference asks for, when it asks for one. */
  number: string | undefined;
  env: EvalEnv;
};

/** What updating a REF field writes; undefined keeps its result. */
function updatedReference({
  instruction,
  loc,
  language,
  number,
  env,
}: UpdatedReferenceOptions): string | undefined {
  const request = parseReference(instruction);
  switch (request?.shows) {
    case "text":
      return referenceText(instruction, env.referenceTexts);
    case "position": {
      const target = lookupBookmark(request.bookmark, env.bookmarks);
      // Paragraph order says nothing within one paragraph or for a text box.
      if (
        !target ||
        target.inTextBox ||
        loc.inTextBox ||
        target.startOrder === loc.order
      ) {
        return undefined;
      }
      return applyTextFormatSwitch(
        formatRelativePosition({
          language,
          relation: target.startOrder < loc.order ? "above" : "below",
        }),
        request.textCase,
      );
    }
    default:
      return number;
  }
}

function evaluateInstructionForUpdate(
  rawInstruction: string,
  loc: ParagraphLocation,
  language: string | undefined,
  env: EvalEnv,
  number?: string,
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
      return fmt ? formatDate(env.clock, fmt) : localeDate(env.clock);
    }

    case "TIME": {
      const fmt = parsed.switches.find((s) => s.switch === "@")?.value;
      return fmt ? formatDate(env.clock, fmt) : localeTime(env.clock);
    }

    case "CREATEDATE":
      return lookupDocProperty("CreateTime", env, parsed);

    case "SAVEDATE":
      return lookupDocProperty("LastSavedTime", env, parsed);

    case "PAGEREF": {
      const target = lookupBookmark(parsed.argument, env.bookmarks);
      if (!target) return undefined;
      if (hasSwitch(parsed, "p")) {
        if (target.page === loc.page) {
          if (target.inTextBox || loc.inTextBox) return undefined;
          return formatRelativePosition({
            language,
            relation: target.startOrder <= loc.order ? "above" : "below",
          });
        }
        return formatRelativePosition({
          language,
          relation: "onPage",
          formattedPage: computePageNumber(
            target.page,
            parsed,
            target.pageFormat,
          ),
        });
      }
      return computePageNumber(target.page, parsed, target.pageFormat);
    }

    case "REF":
      return updatedReference({
        instruction: trimmed,
        loc,
        language,
        number,
        env,
      });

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
      const value = lookupDocProperty(parsed.argument, env, parsed);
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
      const value = lookupDocProperty(propName, env, parsed);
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
  lease: IdLease | undefined;
  layout?: Layout | null;
  getParagraphPmStart?: (paraId: string) => number | undefined;
  /** Each paragraph's fields in order, with the number a numbered REF shows. */
  numberedReferences: ReadonlyMap<string, readonly NumberedReference[]>;
  clock: FieldClock;
  editingMode?: "editing" | "suggesting";
  author?: string;
};

/**
 * Compute the canonical `ReplaceInlineOp[]` that bring every unlocked,
 * supported field in the main story up to date.
 *
 * Returns an empty array when document protection blocks updates or when every
 * field already shows its recomputed result. An exhausted lease returns undefined.
 */
export function updateFieldOps({
  document,
  lease,
  layout,
  getParagraphPmStart,
  numberedReferences,
  clock,
  editingMode = "editing",
  author = "Author",
}: UpdateFieldOpsOptions): ReplaceInlineOp[] | undefined {
  if (isFieldUpdateBlocked(document)) {
    return [];
  }

  const tracked = isFieldUpdateTracked(document, editingMode);
  const dateIso = clock.instant.toISOString();
  const styles = document.package.styles;

  // Compute target display texts over up to MAX_UPDATE_PASSES passes so
  // chained dependencies (e.g. SEQ -> bookmarked caption -> REF, or table cell
  // -> =SUM(ABOVE) -> dependent formula) converge cleanly.
  const latestTextByField = new WeakMap<Field, string>();
  const origByParaId = new Map<string, Paragraph>();
  for (const { paragraph } of paragraphsThroughTextBoxes(
    document,
    OP_STORIES.MAIN,
  )) {
    if (paragraph.paraId !== undefined) {
      origByParaId.set(paragraph.paraId, paragraph);
    }
  }

  let workingDocument = document;

  for (let pass = 0; pass < MAX_UPDATE_PASSES; pass += 1) {
    const { locations, tableGrids, stats } = collectParagraphLocations(
      workingDocument,
      layout,
      getParagraphPmStart,
    );
    const { bookmarks, referenceTexts } = collectBookmarks(
      workingDocument,
      locations,
    );
    const bookmarkTextMap = new Map<string, string>();
    for (const { name, text } of bookmarks.values()) {
      if (text !== undefined) bookmarkTextMap.set(name, text);
    }
    const styleIndex = buildStyleIndex(locations, styles);
    const seqCounters = new Map<string, number>();

    const env: EvalEnv = {
      document: workingDocument,
      stats,
      bookmarks,
      bookmarkTextMap,
      referenceTexts,
      styleIndex,
      tableGrids,
      seqCounters,
      clock,
    };

    const evaluateParagraphFields = <Item extends ParagraphContent>(
      origItems: readonly ParagraphContent[],
      workItems: Item[],
      loc: ParagraphLocation,
      removed: boolean,
      numbers: Iterator<NumberedReference, undefined>,
    ): Item[] => {
      const out = workItems.map((item, idx): Item => {
        const origItem = origItems[idx];
        if (isField(item)) {
          const numbered = numbers.next().value;
          if (removed || item.fldLock === true) return item;
          const language = resolveFieldLanguage(item, loc.paragraph, styles);
          const expandedInstruction =
            item.type === "complexField"
              ? expandFieldCode(item.instruction, item.fieldCode, (nested) =>
                  evaluateInstructionForUpdate(nested, loc, language, env),
                )
              : item.instruction;
          if (expandedInstruction === undefined) return item;
          const computed = evaluateInstructionForUpdate(
            expandedInstruction,
            loc,
            language,
            env,
            numbered?.instruction.trim() === expandedInstruction.trim()
              ? numbered.number
              : undefined,
          );
          if (computed === undefined) return item;
          const origField = origItem && isField(origItem) ? origItem : item;
          latestTextByField.set(origField, computed);
          if (displayTextOf(item) === computed) return item;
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
            numbers,
          );
        });
        return next;
      });
      return out.some((item, index) => item !== workItems[index])
        ? out
        : workItems;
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
        (numberedReferences.get(loc.paragraph.paraId ?? "") ?? []).values(),
      );
      if (nextContent !== loc.paragraph.content) {
        updatedParagraphMap.set(loc.paragraph, nextContent);
      }
    }

    if (updatedParagraphMap.size === 0) break;

    // Produce a lightweight next-pass document with updated paragraph content.
    const cloneBlocks = (blocks: BlockContent[]): BlockContent[] => {
      const next = blocks.map((block): BlockContent => {
        if (block.type === "paragraph") {
          const content = withTextBoxesRewritten(
            updatedParagraphMap.get(block) ?? block.content,
            cloneBlocks,
          );
          return content === block.content
            ? block
            : cloneParagraphWithPropertySource(block, { content });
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
        if (block.type === "blockSdt") {
          return { ...block, content: cloneBlocks(block.content) };
        }
        if (block.type === "blockCustomXml") {
          return { ...block, content: cloneBlocks(block.content) };
        }
        return block;
      });
      return next.some((block, index) => block !== blocks[index])
        ? next
        : blocks;
    };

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
  // Revisions share their id space with comments and annotations, the
  // opened package's among them whether or not the model kept them.
  const idTaken = sharedSpaceTaken(document);
  let from = 1;
  const allocation = { exhausted: false };
  const revision = (id: number): TrackedChangeInfo => ({
    id,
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
          const [removed, added] = freshLeasedIds({
            lease,
            kind: ID_LEASE_KINDS.REVISION,
            count: 2,
            from,
            taken: idTaken,
          });
          if (removed === undefined || added === undefined) {
            allocation.exhausted = true;
            return content;
          }
          from = added + 1;
          const del: TrackedRunChange = {
            type: "deletion",
            info: revision(removed),
            content: [item],
          };
          const ins: TrackedRunChange = {
            type: "insertion",
            info: revision(added),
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
    if (allocation.exhausted) return undefined;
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
