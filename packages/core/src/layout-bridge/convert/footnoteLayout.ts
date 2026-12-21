/**
 * Footnote Layout Utilities
 *
 * Handles scanning for footnote references, mapping them to pages,
 * converting footnote content to measurable FlowBlocks, and measuring the
 * separator stories a footnote area opens with.
 */

import { expectNoteMarkerAttrs } from "../../internal/noteMarkerAttrs";
import { collapseStoryParagraphSpacing } from "../../layout-engine/measure/storyParagraphSpacing";
import { getExactTableRowBottomMargins } from "../../layout-engine/measure/tableCellGrid";
import { layoutTextBoxContent } from "../../layout-engine/measure/textBoxParagraphLayout";
import {
  type ResolvedFlowBlock,
  resolveEffectiveParagraphSpacingTree,
} from "../../layout-engine/paragraphSpacing";
import type {
  FieldTextValues,
  FlowBlock,
  FootnoteContent,
  FootnoteSeparatorBand,
  Measure,
  Page,
  ParagraphBlock,
  Run,
  TableBlock,
  TableCellMeasure,
  TableMeasure,
  TableRowMeasure,
  TextRun,
} from "../../layout-engine/types";
import {
  DEFAULT_TEXTBOX_MARGINS as TEXTBOX_MARGINS,
  FOOTNOTE_ENTRY_MARGIN_BOTTOM,
  FOOTNOTE_FALLBACK_LINE_HEIGHT,
  isFloatingImageRun,
  NOTE_SEPARATOR_RULE_THICKNESS,
  resolveTableWidthPx,
} from "../../layout-engine/types";
import type { DisplayMode } from "../../managers/EditorModeManager";
import { markupViewSources } from "../../prosemirror/conversion/markupViewSource";
import { footnoteToProseDoc } from "../../prosemirror/conversion/toProseDoc";
import { projectStoryMarkupView } from "../../prosemirror/markupViewProjection";
import type {
  Endnote,
  Footnote,
  NumberingDefinitions,
  StyleDefinitions,
  Theme,
} from "../../types/document";
import type { DeepReadonly } from "../../types/documentModel";
import type { NoteStoryKey } from "../../types/editor-story";
import { measureParagraph, NO_FIELD_VALUES } from "../engine/measuring";
import { remapMarkupViewBlocks } from "./markupViewFlow";
import { collectNoteRefs, toFlowBlocks } from "./toFlowBlocks";
import type { ToFlowBlocksOptions } from "./toFlowBlocks";

// Re-exported for back-compat with existing callers that imported the
// constants from this module before they moved to `layout-engine/types`.
export { FOOTNOTE_ENTRY_MARGIN_BOTTOM, FOOTNOTE_FALLBACK_LINE_HEIGHT };

/** Default footnote font size in points */
const FOOTNOTE_FONT_SIZE = 8;

/**
 * Measures a header, footer or note story. `fieldValues` maps a field run's
 * `pmStart` to the text it is measured at; a field it does not name is
 * measured at its cached result.
 */
export type MeasureBlocksFn = (
  blocks: ResolvedFlowBlock[],
  contentWidth: number,
  fieldValues: FieldTextValues,
) => Measure[];

type MeasureNoteStoryOptions = ConvertFootnoteOptions & {
  measureBlocks: MeasureBlocksFn;
};

/**
 * Measures a note story, its fields at the text `resolveFields` gives them.
 * `note` is the note the story is, and absent for a separator story.
 */
export const measureNoteStory = (
  blocks: ResolvedFlowBlock[],
  contentWidth: number,
  options: MeasureNoteStoryOptions,
  note: NoteStoryKey | undefined,
): Measure[] =>
  options.measureBlocks(
    blocks,
    contentWidth,
    options.resolveFields?.(blocks, note) ?? NO_FIELD_VALUES,
  );

export type ConvertFootnoteOptions = Pick<
  ToFlowBlocksOptions,
  "embeddedFontFamilyMap" | "documentFontFacts" | "mathPresentation"
> & {
  /** Whether comment highlights are painted. Defaults to true. */
  showCommentHighlights?: boolean;
  altChunkMarkerText?: string;
  markupView?: DisplayMode;
  styles?: DeepReadonly<StyleDefinitions> | null;
  numbering?: NumberingDefinitions;
  theme?: DeepReadonly<Theme> | null;
  defaultSize?: number;
  fontAlternates?: ToFlowBlocksOptions["fontAlternates"];
  measureBlocks?: MeasureBlocksFn;
  /**
   * Evaluates a note story's fields once, for the note it is (absent for a
   * separator story); each measured line carries their text for the painter.
   * Without it, every field keeps its cached result.
   */
  resolveFields?: (
    blocks: readonly FlowBlock[],
    note: NoteStoryKey | undefined,
  ) => FieldTextValues;
  /** Document-wide `w:defaultTabStop` in twips — forwarded to toFlowBlocks. */
  defaultTabStopTwips?: number;
  lineBreakRules?: ToFlowBlocksOptions["lineBreakRules"];
  doNotUseHTMLParagraphAutoSpacing?: ToFlowBlocksOptions["doNotUseHTMLParagraphAutoSpacing"];
  noExtraLineSpacing?: ToFlowBlocksOptions["noExtraLineSpacing"];
  justificationCompatibility?: ToFlowBlocksOptions["justificationCompatibility"];
  tableIndentCompatibility?: ToFlowBlocksOptions["tableIndentCompatibility"];
  tableSideBorderAlignment?: ToFlowBlocksOptions["tableSideBorderAlignment"];
  forceAnchorLayoutInCell?: ToFlowBlocksOptions["forceAnchorLayoutInCell"];
  automaticHyphenation?: ToFlowBlocksOptions["automaticHyphenation"];
  /**
   * The note's reference text, when it is not the plain display number: an
   * endnote's number in its `w:numFmt` (`i`, `ii`, …). The note shows the same
   * text as its reference mark in the body.
   */
  displayText?: string;
};

// ============================================================================
// 1. Scan FlowBlocks for footnote references
// ============================================================================

/**
 * Scan FlowBlocks for runs with footnoteRefId set.
 * Returns a list of { footnoteId, pmPos } in document order.
 *
 * Recurses into table cells and text-box content so footnote references
 * nested in tables (incl. tables-within-cells) and text boxes still reach
 * the page-assignment step. Without this walk, inline footnote markers
 * render inside the body but never get an entry in the per-page footnote
 * area.
 */
export function collectFootnoteRefs(
  blocks: FlowBlock[],
): { footnoteId: number; pmPos: number }[] {
  return collectNoteRefs(blocks, "footnoteRefId").map(({ noteId, pmPos }) => ({
    footnoteId: noteId,
    pmPos,
  }));
}

/**
 * Scan FlowBlocks for runs with endnoteRefId set, in document order.
 * Same recursive walk as `collectFootnoteRefs`.
 */
export function collectEndnoteRefs(
  blocks: FlowBlock[],
): { endnoteId: number; pmPos: number }[] {
  return collectNoteRefs(blocks, "endnoteRefId").map(({ noteId, pmPos }) => ({
    endnoteId: noteId,
    pmPos,
  }));
}

// ============================================================================
// 1.5 Sequential display numbers + body marker remap
// ============================================================================

type NumberableNote = {
  id: number;
  noteType?: Footnote["noteType"];
};

/**
 * Assign sequential display numbers (1, 2, 3, …) to notes in order of first
 * reference. Word numbers footnotes/endnotes by reference order, not by their
 * `w:id` values, which may be non-contiguous or out of document order. Only
 * `normal` notes are numbered; separator/continuation notes and refs to
 * missing notes consume no number.
 */
export function computeNoteDisplayNumbers(
  notes: readonly NumberableNote[],
  refNoteIds: readonly number[],
): Map<number, number> {
  const numberable = new Set<number>();
  for (const note of notes) {
    if (note.noteType === "normal") {
      numberable.add(note.id);
    }
  }

  const displayNumbers = new Map<number, number>();
  let nextNumber = 1;
  for (const noteId of refNoteIds) {
    if (displayNumbers.has(noteId) || !numberable.has(noteId)) {
      continue;
    }
    displayNumbers.set(noteId, nextNumber);
    nextNumber++;
  }
  return displayNumbers;
}

export type NoteDisplayNumberMaps = {
  /** footnote `w:id` → sequential display number */
  footnoteNumbers?: ReadonlyMap<number, number>;
  /** endnote `w:id` → formatted display text */
  endnoteTexts?: ReadonlyMap<number, string>;
};

/**
 * Rewrite body reference-marker run text from the raw `w:id` (which the PM
 * doc stores as the marker text; the save path serializes from the mark
 * attrs, never from this text) to the sequential display number, so the
 * inline marker matches the number rendered in the note area. Must run
 * before measurement so marker widths match the painted digits. Untouched
 * blocks/runs are returned by reference so the painter's fingerprinting and
 * the incremental measure path see them unchanged. Runs keep their PM range,
 * so click-to-position still resolves into the marker (same contract as the
 * template preview substitution).
 */
export function remapNoteMarkerText(
  blocks: FlowBlock[],
  maps: NoteDisplayNumberMaps,
): FlowBlock[] {
  if (
    (maps.footnoteNumbers?.size ?? 0) === 0 &&
    (maps.endnoteTexts?.size ?? 0) === 0
  ) {
    return blocks;
  }

  let changed = false;
  const next = blocks.map((block) => {
    const remapped = remapNoteMarkerBlock(block, maps);
    changed ||= remapped !== block;
    return remapped;
  });
  return changed ? next : blocks;
}

function remapNoteMarkerBlock(
  block: FlowBlock,
  maps: NoteDisplayNumberMaps,
): FlowBlock {
  if (block.kind === "paragraph") {
    return remapNoteMarkerParagraph(block, maps);
  }
  if (block.kind === "table") {
    return remapNoteMarkerTable(block, maps);
  }
  if (block.kind === "textBox") {
    let boxChanged = false;
    const content = block.content.map((contentBlock) => {
      const remapped =
        contentBlock.kind === "table"
          ? remapNoteMarkerTable(contentBlock, maps)
          : remapNoteMarkerParagraph(contentBlock, maps);
      boxChanged ||= remapped !== contentBlock;
      return remapped;
    });
    return boxChanged ? { ...block, content } : block;
  }
  return block;
}

function remapNoteMarkerTable(
  block: TableBlock,
  maps: NoteDisplayNumberMaps,
): TableBlock {
  let tableChanged = false;
  const rows = block.rows.map((row) => {
    const cells = row.cells.map((cell) => {
      let cellChanged = false;
      const cellBlocks = cell.blocks.map((cellBlock) => {
        const remapped = remapNoteMarkerBlock(cellBlock, maps);
        cellChanged ||= remapped !== cellBlock;
        return remapped;
      });
      return cellChanged ? { ...cell, blocks: cellBlocks } : cell;
    });
    const rowChanged = cells.some((cell, index) => cell !== row.cells[index]);
    tableChanged ||= rowChanged;
    return rowChanged ? { ...row, cells } : row;
  });
  return tableChanged ? { ...block, rows } : block;
}

function remapNoteMarkerParagraph(
  block: ParagraphBlock,
  maps: NoteDisplayNumberMaps,
): ParagraphBlock {
  let changed = false;
  const runs = block.runs.map((run) => {
    const remapped = remapNoteMarkerRun(run, maps);
    changed ||= remapped !== run;
    return remapped;
  });
  return changed ? { ...block, runs } : block;
}

function remapNoteMarkerRun(run: Run, maps: NoteDisplayNumberMaps): Run {
  if (run.kind !== "text") {
    return run;
  }
  const displayText = getRunDisplayText(run, maps);
  if (displayText === undefined) {
    return run;
  }
  return run.text === displayText ? run : { ...run, text: displayText };
}

function getRunDisplayText(
  run: TextRun,
  maps: NoteDisplayNumberMaps,
): string | undefined {
  if (run.footnoteRefId !== undefined) {
    const displayNumber = maps.footnoteNumbers?.get(run.footnoteRefId);
    return displayNumber === undefined ? undefined : String(displayNumber);
  }
  if (run.endnoteRefId !== undefined) {
    return maps.endnoteTexts?.get(run.endnoteRefId);
  }
  return undefined;
}

// ============================================================================
// 2. Map footnote references to pages
// ============================================================================

/**
 * After layout, determine which footnotes appear on which pages.
 * Checks each page's fragments to see if any footnoteRef PM positions fall within.
 *
 * Returns Map<pageNumber, footnoteId[]> in document order.
 */
export function mapFootnotesToPages(
  pages: Page[],
  footnoteRefs: { footnoteId: number; pmPos: number }[],
): Map<number, number[]> {
  const pageFootnotes = new Map<number, number[]>();

  if (footnoteRefs.length === 0) {
    return pageFootnotes;
  }

  // For each footnote ref, find which page it lands on
  for (const ref of footnoteRefs) {
    for (const page of pages) {
      let found = false;
      for (const fragment of page.fragments) {
        const pmStart = fragment.pmStart ?? -1;
        const pmEnd = fragment.pmEnd ?? -1;
        if (
          pmStart >= 0 &&
          pmEnd >= 0 &&
          ref.pmPos >= pmStart &&
          ref.pmPos < pmEnd
        ) {
          const existing = pageFootnotes.get(page.number) ?? [];
          // Avoid duplicates (same footnote shouldn't appear twice on same page)
          if (!existing.includes(ref.footnoteId)) {
            existing.push(ref.footnoteId);
          }
          pageFootnotes.set(page.number, existing);
          found = true;
          break;
        }
      }
      if (found) {
        break;
      }
    }
  }

  return pageFootnotes;
}

// ============================================================================
// 3. Convert footnote content to FlowBlocks + Measures
// ============================================================================

/** A note's blocks as it shows them, its spacing not yet resolved. */
export function noteStoryBlocks(
  footnote: Footnote | Endnote,
  displayNumber: number,
  options: ConvertFootnoteOptions,
): FlowBlock[] {
  const displayText = options.displayText ?? String(displayNumber);
  const { flowBlocks, hasReferenceMark } = convertNoteStoryToFlowBlocks(
    footnote.content,
    options,
    displayText,
  );
  return hasReferenceMark
    ? flowBlocks.map(applyFootnoteBlockPresentation)
    : applyFootnotePresentation(flowBlocks, displayText);
}

/**
 * Convert a Footnote's content paragraphs to FlowBlocks suitable for rendering.
 * Prepends the display number to the first run of the first paragraph.
 */
export function convertFootnoteToContent(
  footnote: Footnote | Endnote,
  displayNumber: number,
  contentWidth: number,
  options: ConvertFootnoteOptions = {},
): FootnoteContent {
  const blocks = resolveEffectiveParagraphSpacingTree(
    noteStoryBlocks(footnote, displayNumber, options),
  );

  const { measureBlocks } = options;
  const measures =
    measureBlocks === undefined
      ? measureFootnoteBlocks(blocks, contentWidth)
      : measureNoteStory(
          blocks,
          contentWidth,
          { ...options, measureBlocks },
          { kind: footnote.type, noteId: footnote.id },
        );

  return {
    id: footnote.id,
    displayNumber,
    blocks,
    measures,
    height: stackedStoryHeight(measures),
  };
}

/**
 * A footnote's blocks stack by height at the foot of a page, where nothing else
 * joins the spacing between its paragraphs. An endnote's flow with the body.
 */
const stackFootnoteContent = (content: FootnoteContent): FootnoteContent => {
  const measures = collapseStoryParagraphSpacing({
    blocks: content.blocks,
    measures: content.measures,
    flowHeightOf: (_block, measure) => storyBlockHeight(measure),
  });
  return { ...content, measures, height: stackedStoryHeight(measures) };
};

/**
 * A note story's content as flow blocks, through the same projection and
 * conversion a note's text takes. `referenceMarkText` is what the story's own
 * `w:footnoteRef`/`w:endnoteRef` mark shows; a story without one (a separator
 * story) is converted as authored.
 */
export function convertNoteStoryToFlowBlocks(
  content: Footnote["content"],
  options: ConvertFootnoteOptions,
  referenceMarkText?: string,
): { flowBlocks: FlowBlock[]; hasReferenceMark: boolean } {
  const proseOptions: Parameters<typeof footnoteToProseDoc>[1] = {};
  if (options.styles) {
    proseOptions.styles = options.styles;
  }
  if (options.theme !== undefined) {
    proseOptions.theme = options.theme;
  }
  if (options.numbering !== undefined) {
    proseOptions.numbering = options.numbering;
  }
  const pmDoc = footnoteToProseDoc(content, proseOptions);
  const flowOptions: Parameters<typeof toFlowBlocks>[1] = {
    showCommentHighlights:
      options.showCommentHighlights !== false &&
      options.markupView !== "no-markup" &&
      options.markupView !== "original",
    ...(options.altChunkMarkerText === undefined
      ? {}
      : { altChunkMarkerText: options.altChunkMarkerText }),
  };
  if (options.mathPresentation !== undefined) {
    flowOptions.mathPresentation = options.mathPresentation;
  }
  if (options.defaultSize !== undefined) {
    flowOptions.defaultSize = options.defaultSize;
  }
  if (options.styles) {
    flowOptions.styles = options.styles;
  }
  if (options.theme !== undefined) {
    flowOptions.theme = options.theme;
  }
  if (options.embeddedFontFamilyMap !== undefined) {
    flowOptions.embeddedFontFamilyMap = options.embeddedFontFamilyMap;
  }
  if (options.documentFontFacts !== undefined) {
    flowOptions.documentFontFacts = options.documentFontFacts;
  }
  if (options.fontAlternates !== undefined) {
    flowOptions.fontAlternates = options.fontAlternates;
  }
  if (options.defaultTabStopTwips !== undefined) {
    flowOptions.defaultTabStopTwips = options.defaultTabStopTwips;
  }
  if (options.lineBreakRules) {
    flowOptions.lineBreakRules = options.lineBreakRules;
  }
  if (options.doNotUseHTMLParagraphAutoSpacing) {
    flowOptions.doNotUseHTMLParagraphAutoSpacing = true;
  }
  if (options.noExtraLineSpacing) {
    flowOptions.noExtraLineSpacing = true;
  }
  if (options.justificationCompatibility) {
    flowOptions.justificationCompatibility = options.justificationCompatibility;
  }
  if (options.tableIndentCompatibility) {
    flowOptions.tableIndentCompatibility = options.tableIndentCompatibility;
  }
  if (options.tableSideBorderAlignment) {
    flowOptions.tableSideBorderAlignment = options.tableSideBorderAlignment;
  }
  if (options.forceAnchorLayoutInCell !== undefined) {
    flowOptions.forceAnchorLayoutInCell = options.forceAnchorLayoutInCell;
  }
  if (options.automaticHyphenation) {
    flowOptions.automaticHyphenation = options.automaticHyphenation;
  }
  // The story's own `w:footnoteRef` shows the number where it sits; only a
  // story without one gets a number put in front of its first paragraph.
  const markupView = options.markupView ?? "all-markup";
  const kind = noteReferenceKind(pmDoc);
  if (markupView !== "all-markup" && kind !== undefined) {
    // A standalone note has no package id. Give the isolated story one so
    // canonical resolution recognizes its automatic note mark.
    const id = 0;
    markupViewSources.set(pmDoc, {
      document: {
        package: {
          document: { content: [] },
          ...(kind === "footnote"
            ? { footnotes: [{ type: kind, id, content }] }
            : { endnotes: [{ type: kind, id, content }] }),
        },
      },
      story: { kind, id },
      options: proseOptions,
    });
  }
  const projection = projectStoryMarkupView({
    doc: pmDoc,
    markupView,
    styles: options.styles,
    numbering: options.numbering,
  });
  const viewDoc = projection.type === "resolved" ? projection.doc : pmDoc;
  const hasReferenceMark =
    (viewDoc === pmDoc ? kind : noteReferenceKind(viewDoc)) !== undefined;
  if (hasReferenceMark && referenceMarkText !== undefined) {
    flowOptions.noteReferenceMarkText = referenceMarkText;
  }
  const converted = toFlowBlocks(viewDoc, flowOptions);
  const flowBlocks = preserveAuthoredFootnoteTerminalParagraph(
    projection.type === "resolved"
      ? remapMarkupViewBlocks(converted, projection)
      : converted,
  );
  return { flowBlocks, hasReferenceMark };
}

function noteReferenceKind(
  doc: ReturnType<typeof footnoteToProseDoc>,
): Footnote["type"] | Endnote["type"] | undefined {
  let kind: Footnote["type"] | Endnote["type"] | undefined;
  doc.descendants((node) => {
    if (kind !== undefined) return false;
    if (node.type.name === "noteMarker")
      kind = expectNoteMarkerAttrs(node).kind;
    return kind === undefined;
  });
  return kind;
}

/** Restore an authored footnote line that the body-only terminal-table policy collapsed. */
function preserveAuthoredFootnoteTerminalParagraph(
  blocks: FlowBlock[],
): FlowBlock[] {
  const finalBlock = blocks.at(-1);
  const precedingBlock = blocks.at(-2);
  if (
    precedingBlock?.kind !== "table" ||
    finalBlock?.kind !== "paragraph" ||
    finalBlock.attrs?.suppressEmptyParagraphHeight !== true
  ) {
    return blocks;
  }

  const attrs = { ...finalBlock.attrs };
  delete attrs.suppressEmptyParagraphHeight;
  return [...blocks.slice(0, -1), { ...finalBlock, attrs }];
}

function measureFootnoteBlocks(
  blocks: FlowBlock[],
  contentWidth: number,
): Measure[] {
  return blocks.map((block) => measureFootnoteBlock(block, contentWidth));
}

function measureFootnoteBlock(block: FlowBlock, contentWidth: number): Measure {
  switch (block.kind) {
    case "paragraph":
      return measureParagraph(block, contentWidth, {
        fieldValues: NO_FIELD_VALUES,
      });

    case "table":
      return measureFootnoteTable(block, contentWidth);

    case "image":
      return {
        kind: "image",
        width: block.width,
        height: block.height,
      };

    case "textBox": {
      const margins = block.margins ?? TEXTBOX_MARGINS;
      const width = block.width;
      const innerWidth = Math.max(1, width - margins.left - margins.right);
      const innerMeasures = block.content.map((contentBlock) => {
        if (contentBlock.kind === "table") {
          return measureFootnoteTable(contentBlock, innerWidth);
        }
        return measureParagraph(contentBlock, innerWidth, {
          fieldValues: NO_FIELD_VALUES,
        });
      });
      const contentHeight = layoutTextBoxContent(
        block.content,
        innerMeasures,
      ).totalHeight;

      return {
        kind: "textBox",
        width,
        height: block.height ?? contentHeight + margins.top + margins.bottom,
        innerMeasures,
      };
    }

    case "pageBreak":
      return { kind: "pageBreak" };

    case "columnBreak":
      return { kind: "columnBreak" };

    case "sectionBreak":
      return { kind: "sectionBreak" };

    default: {
      const exhaustive: never = block;
      return exhaustive;
    }
  }
}

function measureFootnoteTable(
  tableBlock: TableBlock,
  contentWidth: number,
): TableMeasure {
  let columnWidths = tableBlock.columnWidths ?? [];
  const explicitWidth = resolveTableWidthPx(
    tableBlock.width,
    tableBlock.widthType,
    contentWidth,
  );

  if (columnWidths.length === 0) {
    const firstRow = tableBlock.rows.at(0);
    let colCount = 0;
    for (const cell of firstRow?.cells ?? []) {
      colCount += cell.colSpan ?? 1;
    }
    const totalWidth = explicitWidth ?? contentWidth;
    const equalWidth = totalWidth / Math.max(1, colCount);
    columnWidths = Array.from(
      { length: Math.max(1, colCount) },
      () => equalWidth,
    );
  } else if (explicitWidth) {
    const totalWidth = sumColumnWidths(columnWidths);
    if (totalWidth > 0 && Math.abs(totalWidth - explicitWidth) > 1) {
      const scale = explicitWidth / totalWidth;
      columnWidths = columnWidths.map((width) => width * scale);
    }
  }

  const rowSpanEnds: number[] = [];
  const exactRowBottomMargins = getExactTableRowBottomMargins(tableBlock.rows);
  const rows: TableRowMeasure[] = tableBlock.rows.map((row, rowIndex) => {
    let columnIndex = 0;
    const cells: TableCellMeasure[] = row.cells.map((cell) => {
      while ((rowSpanEnds[columnIndex] ?? 0) > rowIndex) {
        columnIndex++;
      }

      const colSpan = cell.colSpan ?? 1;
      let cellWidth = 0;
      for (
        let offset = 0;
        offset < colSpan && columnIndex + offset < columnWidths.length;
        offset++
      ) {
        cellWidth += columnWidths[columnIndex + offset] ?? 0;
      }
      if (cellWidth === 0) {
        cellWidth = cell.width ?? 100;
      }
      columnIndex += colSpan;

      const padding = cell.padding ?? { top: 0, right: 7, bottom: 0, left: 7 };
      const innerWidth = Math.max(1, cellWidth - padding.left - padding.right);
      const blocks = measureFootnoteBlocks(cell.blocks, innerWidth);
      let height = padding.top + padding.bottom;
      for (const measure of blocks) {
        height += getMeasureHeight(measure);
      }

      const cellMeasure: TableCellMeasure = {
        blocks,
        width: cellWidth,
        height,
      };
      if (cell.colSpan !== undefined) {
        cellMeasure.colSpan = cell.colSpan;
      }
      if (cell.rowSpan !== undefined) {
        cellMeasure.rowSpan = cell.rowSpan;
      }
      if ((cell.rowSpan ?? 1) > 1) {
        const rowSpanEnd = rowIndex + (cell.rowSpan ?? 1);
        for (let offset = 0; offset < colSpan; offset++) {
          rowSpanEnds[columnIndex - colSpan + offset] = rowSpanEnd;
        }
      }
      return cellMeasure;
    });

    let contentHeight = 0;
    for (const cell of cells) {
      contentHeight = Math.max(contentHeight, cell.height);
    }
    const explicitHeight = row.height;
    let height = contentHeight;
    if (explicitHeight !== undefined && row.heightRule === "exact") {
      height = explicitHeight + (exactRowBottomMargins[rowIndex] ?? 0);
    } else if (explicitHeight !== undefined) {
      height = Math.max(contentHeight, explicitHeight);
    }

    return { cells, height };
  });

  let totalHeight = 0;
  for (const row of rows) {
    totalHeight += row.height;
  }

  return {
    kind: "table",
    rows,
    columnWidths,
    totalWidth: sumColumnWidths(columnWidths) || explicitWidth || contentWidth,
    totalHeight,
  };
}

function sumColumnWidths(columnWidths: number[]): number {
  let total = 0;
  for (const width of columnWidths) {
    total += width;
  }
  return total;
}

function getMeasureHeight(measure: Measure): number {
  if (measure.kind === "paragraph" || measure.kind === "table") {
    return measure.totalHeight;
  }
  if (measure.kind === "image" || measure.kind === "textBox") {
    return measure.height;
  }
  return 0;
}

export function applyFootnotePresentation(
  blocks: FlowBlock[],
  displayNumber: number | string,
): FlowBlock[] {
  if (blocks.length === 0) {
    return [
      {
        kind: "paragraph",
        id: `fn-empty-${displayNumber}`,
        runs: [
          {
            kind: "text",
            text: `${displayNumber}  `,
            fontSize: FOOTNOTE_FONT_SIZE,
            superscript: true,
          },
        ],
      } satisfies ParagraphBlock,
    ];
  }

  const output = blocks.map(applyFootnoteBlockPresentation);

  const first = output[0];
  if (first?.kind === "paragraph") {
    output[0] = {
      ...first,
      runs: [createFootnoteNumberRun(displayNumber, first), ...first.runs],
    };
  } else {
    output.unshift({
      kind: "paragraph",
      id: `fn-number-${displayNumber}`,
      runs: [
        {
          kind: "text",
          text: `${displayNumber}  `,
          fontSize: FOOTNOTE_FONT_SIZE,
          superscript: true,
        },
      ],
    });
  }

  return output;
}

function createFootnoteNumberRun(
  displayNumber: number | string,
  paragraph: ParagraphBlock,
): TextRun {
  const firstFormattedRun = paragraph.runs.find(
    (run) => run.kind === "text" || run.kind === "tab" || run.kind === "field",
  );
  const suffix = resolveFootnoteNumberSuffix(paragraph.runs);
  const text = `${displayNumber}${suffix === FOOTNOTE_NUMBER_SUFFIX.SEPARATED ? " " : ""}`;
  const numberRun: TextRun = {
    kind: "text",
    text,
    fontSize:
      firstFormattedRun?.fontSize ??
      paragraph.attrs?.defaultFontSize ??
      FOOTNOTE_FONT_SIZE,
    superscript: true,
  };
  const embeddedFontFamilyMap =
    firstFormattedRun?.embeddedFontFamilyMap ??
    paragraph.attrs?.embeddedFontFamilyMap;
  if (embeddedFontFamilyMap) {
    numberRun.embeddedFontFamilyMap = embeddedFontFamilyMap;
  }
  const documentFontFacts =
    firstFormattedRun?.documentFontFacts ?? paragraph.attrs?.documentFontFacts;
  if (documentFontFacts !== undefined) {
    numberRun.documentFontFacts = documentFontFacts;
  }
  const fontFamily =
    firstFormattedRun?.fontFamily ?? paragraph.attrs?.defaultFontFamily;
  if (fontFamily) {
    numberRun.fontFamily = fontFamily;
  }
  const alternateFontFamily =
    firstFormattedRun?.fontFamily !== undefined
      ? firstFormattedRun.alternateFontFamily
      : paragraph.attrs?.defaultAlternateFontFamily;
  if (alternateFontFamily) {
    numberRun.alternateFontFamily = alternateFontFamily;
  }
  return numberRun;
}

const FOOTNOTE_NUMBER_SUFFIX = {
  ATTACHED: "none",
  SEPARATED: "space",
} as const;

type FootnoteNumberSuffix =
  (typeof FOOTNOTE_NUMBER_SUFFIX)[keyof typeof FOOTNOTE_NUMBER_SUFFIX];

// Closing/final punctuation belongs to the reconstructed marker. Sentence
// terminals and common international comma/colon/semicolon forms can also be
// authored label suffixes. Opening punctuation/quotes, dashes, and connectors
// deliberately stay outside this set because they commonly begin ordinary prose.
const ATTACHED_FOOTNOTE_SUFFIX_PATTERN =
  /^(?:[\p{Pe}\p{Pf}\p{Sentence_Terminal}]|[,;:\u060c\u061b\u3001\uff0c\uff1a\uff1b])/u;
const LEADING_WHITESPACE_PATTERN = /^\s/u;

function resolveTextFootnoteNumberSuffix(text: string): FootnoteNumberSuffix {
  if (
    LEADING_WHITESPACE_PATTERN.test(text) ||
    ATTACHED_FOOTNOTE_SUFFIX_PATTERN.test(text)
  ) {
    return FOOTNOTE_NUMBER_SUFFIX.ATTACHED;
  }
  return FOOTNOTE_NUMBER_SUFFIX.SEPARATED;
}

function resolveRunFootnoteNumberSuffix(
  run: Run,
): FootnoteNumberSuffix | undefined {
  switch (run.kind) {
    case "text":
      return run.text.length === 0
        ? undefined
        : resolveTextFootnoteNumberSuffix(run.text);
    case "tab":
    case "lineBreak":
      return FOOTNOTE_NUMBER_SUFFIX.ATTACHED;
    case "field":
      return resolveTextFootnoteNumberSuffix(run.fallback || "1");
    case "image":
      return isFloatingImageRun(run)
        ? undefined
        : FOOTNOTE_NUMBER_SUFFIX.SEPARATED;
    case "math":
      return FOOTNOTE_NUMBER_SUFFIX.SEPARATED;
    case "renderedPageBreak":
      return undefined;
    default: {
      const exhaustiveRun: never = run;
      return exhaustiveRun;
    }
  }
}

function resolveFootnoteNumberSuffix(runs: Run[]): FootnoteNumberSuffix {
  for (const run of runs) {
    const suffix = resolveRunFootnoteNumberSuffix(run);
    if (suffix !== undefined) {
      return suffix;
    }
  }
  return FOOTNOTE_NUMBER_SUFFIX.SEPARATED;
}

function applyFootnoteBlockPresentation(block: FlowBlock): FlowBlock {
  if (block.kind === "paragraph") {
    return applyFootnoteParagraphPresentation(block);
  }
  if (block.kind === "table") {
    return applyFootnoteTablePresentation(block);
  }
  if (block.kind === "textBox") {
    return {
      ...block,
      content: block.content.map((contentBlock) =>
        contentBlock.kind === "table"
          ? applyFootnoteTablePresentation(contentBlock)
          : applyFootnoteParagraphPresentation(contentBlock),
      ),
    };
  }
  return block;
}

function applyFootnoteTablePresentation(block: TableBlock): TableBlock {
  return {
    ...block,
    rows: block.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => ({
        ...cell,
        blocks: cell.blocks.map(applyFootnoteBlockPresentation),
      })),
    })),
  };
}

function applyFootnoteParagraphPresentation(
  block: ParagraphBlock,
): ParagraphBlock {
  return {
    ...block,
    runs: block.runs.map(applyFootnoteRunPresentation),
  };
}

function applyFootnoteRunPresentation(run: Run): Run {
  if (
    (run.kind === "text" || run.kind === "tab" || run.kind === "field") &&
    run.fontSize === undefined
  ) {
    return { ...run, fontSize: FOOTNOTE_FONT_SIZE };
  }
  return run;
}

// ============================================================================
// 4. Build per-page footnote content and reserved heights
// ============================================================================

/** Flow height of one measured note-story block. */
function storyBlockHeight(measure: Measure): number {
  if (measure.kind === "paragraph" || measure.kind === "table") {
    return measure.totalHeight;
  }
  return measure.kind === "image" || measure.kind === "textBox"
    ? measure.height
    : 0;
}

function stackedStoryHeight(measures: readonly Measure[]): number {
  let height = 0;
  for (const measure of measures) {
    height += storyBlockHeight(measure);
  }
  return height;
}

/**
 * The `w:separator` footnote story (§17.11.23) as a page's footnote area opens
 * with it. The separator mark sits in an ordinary paragraph, so the story's
 * lines and the spacing its paragraphs take from the cascade (§17.3.1.33,
 * §17.7.2) all lie above the first note. The rule is drawn across the middle
 * of the story's first line.
 *
 * `undefined` for a document without a separator story: the area then opens
 * with the default band.
 */
export function measureFootnoteSeparatorBand(
  separator: Footnote | undefined,
  contentWidth: number,
  options: ConvertFootnoteOptions & { measureBlocks: MeasureBlocksFn },
): FootnoteSeparatorBand | undefined {
  if (separator === undefined) {
    return undefined;
  }
  const flowBlocks = resolveEffectiveParagraphSpacingTree(
    convertNoteStoryToFlowBlocks(separator.content, options).flowBlocks,
  );
  if (flowBlocks.length === 0) {
    return undefined;
  }
  const measures = collapseStoryParagraphSpacing({
    blocks: flowBlocks,
    measures: measureNoteStory(flowBlocks, contentWidth, options, undefined),
    flowHeightOf: (_block, measure) => storyBlockHeight(measure),
  });
  const height = stackedStoryHeight(measures);
  const first = flowBlocks[0];
  const firstMeasure = measures[0];
  const firstLine =
    firstMeasure?.kind === "paragraph" ? firstMeasure.lines[0] : undefined;
  const lead =
    first?.kind === "paragraph" ? (first.attrs?.spacing?.before ?? 0) : 0;
  const ruleTop =
    firstLine === undefined
      ? Math.max(0, (height - NOTE_SEPARATOR_RULE_THICKNESS) / 2)
      : lead + (firstLine.lineHeight - NOTE_SEPARATOR_RULE_THICKNESS) / 2;
  return { height, ruleTop: Math.min(ruleTop, height) };
}

/**
 * Build footnote content for all footnotes referenced in the document.
 * Returns a Map<footnoteId, FootnoteContent>.
 */
export function buildFootnoteContentMap(
  footnotes: Footnote[],
  footnoteRefs: { footnoteId: number }[],
  contentWidth: number,
  options: ConvertFootnoteOptions = {},
): Map<number, FootnoteContent> {
  const contentMap = new Map<number, FootnoteContent>();
  const footnoteById = new Map<number, Footnote>();

  for (const fn of footnotes) {
    if (fn.noteType === "normal") {
      footnoteById.set(fn.id, fn);
    }
  }

  // Display numbers follow first-appearance order — the same map that
  // drives the body marker remap, so area and marker can never disagree.
  const displayNumbers = computeNoteDisplayNumbers(
    footnotes,
    footnoteRefs.map((ref) => ref.footnoteId),
  );

  for (const [footnoteId, displayNumber] of displayNumbers) {
    const footnote = footnoteById.get(footnoteId);
    if (!footnote) {
      continue;
    }
    contentMap.set(
      footnoteId,
      stackFootnoteContent(
        convertFootnoteToContent(
          footnote,
          displayNumber,
          contentWidth,
          options,
        ),
      ),
    );
  }

  return contentMap;
}
