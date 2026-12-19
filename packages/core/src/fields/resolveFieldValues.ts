import { panic } from "better-result";

import {
  computePageNumber,
  getFormatSwitch,
  parseFieldInstruction,
} from "../docx/fieldParser";
import type { ParsedFieldInstruction } from "../docx/fieldParser";
import { collectFieldRuns } from "../layout-engine/fieldRuns";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import type { TableFragmentOpening } from "../layout-engine/measure/measureTypes";
import { measuredFieldText } from "../layout-engine/measure/paragraphMeasureShared";
import {
  tableFragmentMeasure,
  type TableFragmentRowClip,
  tableFragmentRowClips,
} from "../layout-engine/measure/tableFragmentRows";
import { isTextOutsideBand } from "../layout-engine/measure/tableVisibleBand";
import {
  type TableGeometrySource,
  tableGeometrySource,
  type TableRowFieldLine,
  tableRowFieldLines,
} from "../layout-engine/tableRowBreak";
import type {
  BlockId,
  FieldFormulaPart,
  FieldRun,
  FieldTextValues,
  FlowBlock,
  Measure,
  MeasuredFieldText,
  Page,
  TableBlock,
} from "../layout-engine/types";
import type { NumberFormat } from "../types/document";
import type { NoteStoryKey } from "../types/editor-story";
import { maxOf } from "../utils/extremes";
import { evaluateField } from "./evaluateField";
import type { FieldClock } from "./fieldClock";
import type { FieldContext } from "./fieldContext";
import { evaluateFieldFormula } from "./formulaField";
import {
  runningStyleReferenceMeasureText,
  type RunningStyleReferences,
} from "./runningStyleReferences";

/** Layout-derived inputs shared by every field, regardless of its position. */
export type SharedFieldInputs = {
  totalPages: number;
  bookmarkPages: ReadonlyMap<string, number>;
  bookmarkText: ReadonlyMap<string, string>;
  seqValues: ReadonlyMap<number, number>;
  /** Section index -> page count, for SECTIONPAGES. */
  sectionPageCounts: ReadonlyMap<number, number>;
  clock: FieldClock;
};

export type StoryFieldInputs = Pick<
  SharedFieldInputs,
  "bookmarkPages" | "bookmarkText" | "seqValues" | "sectionPageCounts"
> & { getRunningStyleReferences?: () => RunningStyleReferences };

/** The page a field is painted on, once: in the body or in a note. */
export type FieldPlace = {
  readonly page: number;
  readonly pageFormat?: NumberFormat;
  readonly sectionIndex: number;
};

type FieldAnchor =
  /** A run of a top-level paragraph: placed by the line that holds it. */
  | { type: "line"; blockId: BlockId; runIndex: number; run: FieldRun }
  /** A run inside a text box: placed with the box. */
  | { type: "block"; blockId: BlockId; run: FieldRun }
  | { type: "tableRow"; blockId: BlockId; rowIndex: number; run: FieldRun };

/** A field placement could not find: its row's first page stands in. */
export type UnplacedField = {
  readonly pmStart: number;
  readonly detail: string;
};

export type ResolvedFieldValues = {
  /** Field run `pmStart` -> its text, evaluated for the page it lands on. */
  values: Map<number, MeasuredFieldText>;
  /**
   * True when at least one field resolved to text that differs from what it
   * was measured at without values (its cached result). The driver uses this
   * to skip re-layout when nothing moved.
   */
  changed: boolean;
  /** Fields in a split table row whose line no part of the row holds. */
  unplaced: readonly UnplacedField[];
};

export type ResolveFieldValuesOptions = {
  readonly blocks: readonly FlowBlock[];
  /** The measures `pages` were laid out from, one per block. */
  readonly measures: readonly Measure[];
  readonly pages: readonly Page[];
  readonly shared: SharedFieldInputs;
};

/**
 * Resolve every body field run to its text against a finished layout, keyed
 * by the run's `pmStart`. The body is painted once, so a field is `fixed`:
 * evaluated for the page the line holding it lands on (a field inside a table
 * the page showing its line of the row, one inside a text box the box's page) and
 * painted exactly as measured. A repeated table header row is painted on every
 * page it repeats on, so a page number or page formula in it is `perPage`,
 * measured at the widest value those pages give. Feed `values` back into
 * `measureBlocks({ fieldValues })` and lay out again until they settle.
 */
export function resolveFieldValues({
  blocks,
  measures,
  pages,
  shared,
}: ResolveFieldValuesOptions): ResolvedFieldValues {
  if (measures.length !== blocks.length) {
    panic(
      `resolveFieldValues needs one measure per block (${String(blocks.length)} blocks, ${String(measures.length)} measures)`,
    );
  }
  const measureById = new Map<BlockId, Measure>();
  const tableById = new Map<BlockId, TableBlock>();
  for (const [index, block] of blocks.entries()) {
    // SAFETY: the lengths are equal, checked above.
    measureById.set(block.id, measures[index]!);
    if (block.kind === "table") {
      tableById.set(block.id, block);
    }
  }
  const fields: FieldAnchor[] = [];
  for (const block of blocks) {
    collectFieldAnchors(block, fields);
  }
  const blockPage = buildBlockPageMap(pages);
  const linePages = buildParagraphLinePageMap(pages);
  const tableRowShowings = fields.some(({ type }) => type === "tableRow")
    ? buildTableRowShowings({ pages, measureById, tableById })
    : NO_TABLE_ROW_SHOWINGS;
  // Each fragment's opening places a row's lines in its own geometry, so
  // the caches are per opening; fragments without one share the plain one.
  const rowFieldLines = new Map<
    TableFragmentOpening | undefined,
    Map<string, ReadonlyMap<FieldRun, TableRowFieldLine>>
  >();
  const geometrySources = new Map<
    TableFragmentOpening | undefined,
    Map<BlockId, TableGeometrySource>
  >();
  const tableRowFieldLine = ({
    tableId,
    rowIndex,
    run,
    opening,
  }: TableRowFieldLineQuery): TableRowFieldLine | undefined => {
    const key = tableRowKey(tableId, rowIndex);
    let openingLines = rowFieldLines.get(opening);
    if (openingLines === undefined) {
      openingLines = new Map();
      rowFieldLines.set(opening, openingLines);
    }
    let lines = openingLines.get(key);
    if (lines === undefined) {
      const table = tableById.get(tableId);
      const measure = measureById.get(tableId);
      if (table && measure?.kind === "table") {
        let sources = geometrySources.get(opening);
        if (sources === undefined) {
          sources = new Map();
          geometrySources.set(opening, sources);
        }
        let source = sources.get(tableId);
        if (source === undefined) {
          source = tableGeometrySource(table, measure, opening);
          sources.set(tableId, source);
        }
        lines = tableRowFieldLines(source, rowIndex);
      } else {
        lines = new Map();
      }
      openingLines.set(key, lines);
    }
    return lines.get(run);
  };
  const values = new Map<number, MeasuredFieldText>();
  const unplaced: UnplacedField[] = [];
  let changed = false;

  for (const field of fields) {
    const { run } = field;
    if (run.pmStart === undefined) {
      continue;
    }
    const placement = resolveAnchorPlace(field, {
      blockPage,
      linePages,
      tableRowShowings,
      tableRowFieldLine,
      measureById,
    });
    let measured: MeasuredFieldText;
    switch (placement.kind) {
      case "page":
        measured = fixedFieldText(run, run.pmStart, placement.place, shared);
        break;
      case "repeated":
        measured = repeatedFieldText(run, run.pmStart, {
          places: placement.places,
          shared,
        });
        break;
      case "unplaced":
        unplaced.push({ pmStart: run.pmStart, detail: placement.detail });
        measured = fixedFieldText(run, run.pmStart, placement.place, shared);
        break;
      default:
        placement satisfies never;
        return panic("unhandled field placement");
    }
    values.set(run.pmStart, measured);
    if (
      !measuredFieldTextEqual(measured, measuredFieldText(run, NO_FIELD_VALUES))
    ) {
      changed = true;
    }
  }

  return { values, changed, unplaced };
}

/**
 * A field in a repeated header row: one that reads the page paints each
 * copy's own page, measured at the widest; any other paints its first copy's.
 */
type RepeatedFieldTextInputs = {
  readonly places: readonly [FieldPlace, ...FieldPlace[]];
  readonly shared: SharedFieldInputs;
};

const repeatedFieldText = (
  run: FieldRun,
  instanceId: number,
  { places: [first, ...repeats], shared }: RepeatedFieldTextInputs,
): MeasuredFieldText => {
  const own = fixedFieldText(run, instanceId, first, shared);
  if (
    !readsPage(run, parseFieldInstruction(run.instruction || run.fieldType))
  ) {
    return own;
  }
  let widest = own.type === "fixed" ? own.text : own.measureText;
  for (const place of repeats) {
    const copy = fixedFieldText(run, instanceId, place, shared);
    const text = copy.type === "fixed" ? copy.text : copy.measureText;
    if (formattedPageWidthScore(text) > formattedPageWidthScore(widest)) {
      widest = text;
    }
  }
  return { type: "perPage", measureText: widest };
};

/** What a note's fields read off a laid-out body. */
export type NoteFieldInputs = {
  /** Each note's page, from {@link buildNotePlaces}. */
  readonly places: ReadonlyMap<string, FieldPlace>;
  readonly shared: SharedFieldInputs;
};

/**
 * The text of each field in one note story, painted once like the body:
 * evaluated for the page the note lands on and painted exactly as measured. A
 * note not placed yet, or a separator story (`note` absent), reads page 1. A
 * `STYLEREF` keeps its cached result, as in the body.
 */
export function resolveNoteFieldValues(
  blocks: readonly FlowBlock[],
  note: NoteStoryKey | undefined,
  { places, shared }: NoteFieldInputs,
): Map<number, MeasuredFieldText> {
  const place = note === undefined ? undefined : places.get(noteKey(note));
  const values = new Map<number, MeasuredFieldText>();
  const fields: FieldRun[] = [];
  for (const block of blocks) {
    collectFieldRuns(block, fields);
  }
  for (const run of fields) {
    if (run.pmStart !== undefined) {
      values.set(run.pmStart, fixedFieldText(run, run.pmStart, place, shared));
    }
  }
  return values;
}

/** Note inputs before the body is laid out: no note is placed yet. */
export const unplacedNoteFieldInputs = (
  totalPages: number,
  clock: FieldClock,
): NoteFieldInputs => ({
  places: new Map(),
  shared: {
    totalPages,
    bookmarkPages: EMPTY_STRING_NUMBER,
    bookmarkText: EMPTY_STRING_STRING,
    seqValues: EMPTY_NUMBER_NUMBER,
    sectionPageCounts: EMPTY_NUMBER_NUMBER,
    clock,
  },
});

/** One note story's fields as they were measured. */
export type NoteStoryFields = {
  readonly blocks: readonly FlowBlock[];
  readonly note: NoteStoryKey | undefined;
  readonly values: FieldTextValues;
};

/** Whether every note story was measured at the text `inputs` gives it. */
export const noteFieldsSettled = (
  stories: readonly NoteStoryFields[],
  inputs: NoteFieldInputs,
): boolean =>
  stories.every(({ blocks, note, values }) =>
    fieldValuesEqual(values, resolveNoteFieldValues(blocks, note, inputs)),
  );

const fixedFieldText = (
  run: FieldRun,
  instanceId: number,
  place: FieldPlace | undefined,
  shared: SharedFieldInputs,
): MeasuredFieldText => {
  const sectionPages =
    place === undefined
      ? undefined
      : shared.sectionPageCounts.get(place.sectionIndex);
  const context: FieldContext = {
    pageNumber: place?.page ?? 1,
    ...(place?.pageFormat === undefined
      ? {}
      : { pageNumberFormat: place.pageFormat }),
    totalPages: shared.totalPages,
    bookmarkPages: shared.bookmarkPages,
    bookmarkText: shared.bookmarkText,
    seqValues: shared.seqValues,
    clock: shared.clock,
    ...(sectionPages === undefined ? {} : { sectionPages }),
  };
  const parsed = parseFieldInstruction(run.instruction || run.fieldType);
  const text = evaluateField(parsed, context, {
    fallback: run.fallback ?? "",
    instanceId,
    ...(run.fldLock ? { locked: true } : {}),
    ...(run.formula === undefined ? {} : { formula: run.formula }),
  });
  return { type: "fixed", text };
};

/** Where each note's fields are painted: the first page that shows it. */
export function buildNotePlaces(
  pages: readonly Page[],
  noteOfBlock: (blockId: BlockId) => NoteStoryKey | undefined,
): Map<string, FieldPlace> {
  const places = new Map<string, FieldPlace>();
  for (const page of pages) {
    const place = pagePlace(page);
    for (const noteId of page.footnoteIds ?? []) {
      const key = noteKey({ kind: "footnote", noteId });
      if (!places.has(key)) {
        places.set(key, place);
      }
    }
    for (const fragment of page.fragments) {
      const note = noteOfBlock(fragment.blockId);
      if (note !== undefined && !places.has(noteKey(note))) {
        places.set(noteKey(note), place);
      }
    }
  }
  return places;
}

const noteKey = ({ kind, noteId }: NoteStoryKey): string =>
  `${kind}:${String(noteId)}`;

const pagePlace = (page: Page): FieldPlace => ({
  page: page.logicalNumber,
  ...(page.logicalNumberFormat === undefined
    ? {}
    : { pageFormat: page.logicalNumberFormat }),
  sectionIndex: page.sectionIndex ?? 0,
});

const EMPTY_STRING_NUMBER: ReadonlyMap<string, number> = new Map();
const EMPTY_STRING_STRING: ReadonlyMap<string, string> = new Map();
const EMPTY_NUMBER_NUMBER: ReadonlyMap<number, number> = new Map();

const PER_PAGE_FIELD_TYPES: ReadonlySet<ParsedFieldInstruction["type"]> =
  new Set(["PAGE", "NUMPAGES", "SECTIONPAGES"]);

/**
 * Whether a field in a header, a footer or a repeated table header row paints
 * its value for the page it is drawn on rather than once: page numbers and
 * page formulas, unless locked. The painter evaluates only these, from the
 * page facts alone.
 */
const readsPage = (run: FieldRun, parsed: ParsedFieldInstruction): boolean =>
  !run.fldLock &&
  (run.formula !== undefined || PER_PAGE_FIELD_TYPES.has(parsed.type));

type StoryFieldValuesOptions = {
  readonly blocks: readonly FlowBlock[];
  /** Page-number fields reserve this page count's width. */
  readonly pageCount: number;
  readonly clock: FieldClock;
  readonly inputs?: Partial<StoryFieldInputs>;
};

/**
 * The text of each field in a header or footer, laid out once but painted on
 * every page that shows it, with that page's number. Page-number fields
 * (PAGE/NUMPAGES/SECTIONPAGES) and page formulas are reserved at the widest
 * value any page shows (`pageCount` pages) so a multi-digit number on a later
 * page can't wrap differently than the single layout; a STYLEREF reserves
 * space for the running heading. Every other field is evaluated once here,
 * and painted as measured.
 */
export function buildStoryFieldValues({
  blocks,
  pageCount,
  clock,
  inputs,
}: StoryFieldValuesOptions): Map<number, MeasuredFieldText> {
  const values = new Map<number, MeasuredFieldText>();
  const fields: FieldRun[] = [];
  for (const block of blocks) {
    collectFieldRuns(block, fields);
  }
  if (fields.length === 0) {
    return values;
  }

  const context: FieldContext = {
    pageNumber: pageCount,
    totalPages: pageCount,
    sectionPages: pageCount,
    bookmarkPages: inputs?.bookmarkPages ?? EMPTY_STRING_NUMBER,
    bookmarkText: inputs?.bookmarkText ?? EMPTY_STRING_STRING,
    seqValues: inputs?.seqValues ?? EMPTY_NUMBER_NUMBER,
    clock,
  };
  for (const run of fields) {
    if (run.pmStart === undefined) {
      continue;
    }
    const parsed = parseFieldInstruction(run.instruction || run.fieldType);
    if (parsed.type === "STYLEREF" && !run.fldLock) {
      values.set(run.pmStart, {
        type: "perPage",
        measureText:
          runningStyleReferenceMeasureText(
            parsed,
            inputs?.getRunningStyleReferences?.(),
          ) ??
          run.fallback ??
          "",
      });
      continue;
    }
    if (run.formula !== undefined && !run.fldLock) {
      values.set(run.pmStart, {
        type: "perPage",
        measureText: widestFormulaValue(
          run.formula,
          context,
          pageCount,
          run.fallback ?? "",
        ),
      });
      continue;
    }
    const fieldContext: FieldContext = {
      ...context,
      ...(parsed.type === "PAGE"
        ? { pageNumber: widestFormattedPageNumber(parsed, pageCount) }
        : {}),
      ...(parsed.type === "SECTIONPAGES"
        ? {
            sectionPages: widestSectionPageCount(
              parsed,
              pageCount,
              inputs?.sectionPageCounts,
            ),
          }
        : {}),
    };
    const text = evaluateField(parsed, fieldContext, {
      fallback: run.fallback ?? "",
      instanceId: run.pmStart,
      ...(run.fldLock ? { locked: true } : {}),
    });
    values.set(
      run.pmStart,
      readsPage(run, parsed)
        ? { type: "perPage", measureText: text }
        : { type: "fixed", text },
    );
  }
  return values;
}

/**
 * A page formula's value is not monotonic in the page number
 * (`{ = { NUMPAGES } - { PAGE } }` is widest on page 1), so its header/footer
 * width is reserved at the widest value it takes on any page.
 */
function widestFormulaValue(
  formula: readonly FieldFormulaPart[],
  context: FieldContext,
  pageCount: number,
  fallback: string,
): string {
  let widest: string | undefined;
  let widestScore = -1;
  for (let page = 1; page <= Math.max(pageCount, 1); page += 1) {
    const value = evaluateFieldFormula(formula, {
      ...context,
      pageNumber: page,
    });
    if (value === undefined) {
      continue;
    }
    const score = formattedPageWidthScore(value);
    if (score > widestScore) {
      widest = value;
      widestScore = score;
    }
  }
  return widest ?? fallback;
}

function widestSectionPageCount(
  parsed: ParsedFieldInstruction,
  fallbackPageCount: number,
  sectionPageCounts: ReadonlyMap<number, number> | undefined,
): number {
  if (!sectionPageCounts || sectionPageCounts.size === 0) {
    return fallbackPageCount;
  }
  return widestFormattedCount(parsed, Array.from(sectionPageCounts.values()));
}

function widestFormattedPageNumber(
  parsed: ParsedFieldInstruction,
  pageCount: number,
): number {
  return widestFormattedCount(
    parsed,
    Array.from({ length: pageCount }, (_, index) => index + 1),
  );
}

function widestFormattedCount(
  parsed: ParsedFieldInstruction,
  counts: readonly number[],
): number {
  const format = getFormatSwitch(parsed)?.toUpperCase();
  if (format !== "ROMAN" && format !== "ALPHABETIC") {
    return maxOf(counts, 1);
  }

  const first = counts.at(0) ?? 1;
  let widestPage = first;
  let widestWidth = formattedPageWidthScore(computePageNumber(first, parsed));

  for (const page of counts.slice(1)) {
    const width = formattedPageWidthScore(computePageNumber(page, parsed));
    if (width > widestWidth) {
      widestPage = page;
      widestWidth = width;
    }
  }

  return widestPage;
}

function formattedPageWidthScore(value: string): number {
  let score = 0;
  for (const char of value) {
    score += PAGE_WIDTH_SCORE[char] ?? 3;
  }
  return score;
}

// Header/footer field resolution also runs in non-DOM tests; keep this a small
// deterministic score instead of using canvas-backed text measurement here.
const PAGE_WIDTH_SCORE: Readonly<Record<string, number>> = {
  I: 1,
  L: 3,
  V: 4,
  X: 4,
  C: 5,
  D: 5,
  M: 5,
  W: 5,
};

/** Whether two resolved-value maps are identical, for loop convergence. */
export function fieldValuesEqual(
  a: FieldTextValues,
  b: FieldTextValues,
): boolean {
  if (a.size !== b.size) {
    return false;
  }
  for (const [key, value] of a) {
    if (!measuredFieldTextEqual(b.get(key), value)) {
      return false;
    }
  }
  return true;
}

/** First page (and its section) each top-level block lands on. */
function buildBlockPageMap(pages: readonly Page[]): Map<BlockId, FieldPlace> {
  const map = new Map<BlockId, FieldPlace>();
  for (const page of pages) {
    for (const fragment of page.fragments) {
      if (!map.has(fragment.blockId)) {
        map.set(fragment.blockId, pagePlace(page));
      }
    }
  }
  return map;
}

type LineRange = {
  readonly fromLine: number;
  readonly toLine: number;
  readonly place: FieldPlace;
};

/** Each paragraph's line ranges, with the page each range is placed on. */
function buildParagraphLinePageMap(
  pages: readonly Page[],
): Map<BlockId, LineRange[]> {
  const map = new Map<BlockId, LineRange[]>();
  for (const page of pages) {
    for (const fragment of page.fragments) {
      if (fragment.kind !== "paragraph") {
        continue;
      }
      const ranges = map.get(fragment.blockId) ?? [];
      ranges.push({
        fromLine: fragment.fromLine,
        toLine: fragment.toLine,
        place: pagePlace(page),
      });
      map.set(fragment.blockId, ranges);
    }
  }
  return map;
}

/** A page showing a table row itself, and the part of the row it shows. */
type TableRowPart = {
  readonly place: FieldPlace;
  /** Undefined when the page shows the row whole. */
  readonly clip: TableFragmentRowClip | undefined;
  /** The opening of the band the part cuts, in whose geometry its clip lies. */
  readonly opening: TableFragmentOpening | undefined;
};

type TableRowShowings = {
  /** In page order. */
  readonly parts: TableRowPart[];
  /** Pages that repeat the row as a header row, in page order. */
  readonly repeats: FieldPlace[];
};

const NO_TABLE_ROW_SHOWINGS: ReadonlyMap<string, TableRowShowings> = new Map();

type BuildTableRowShowingsOptions = {
  readonly pages: readonly Page[];
  readonly measureById: ReadonlyMap<BlockId, Measure>;
  readonly tableById: ReadonlyMap<BlockId, TableBlock>;
};

/** Every page showing each table row, itself or as a repeated header row. */
function buildTableRowShowings({
  pages,
  measureById,
  tableById,
}: BuildTableRowShowingsOptions): Map<string, TableRowShowings> {
  const map = new Map<string, TableRowShowings>();
  const showingsOf = (blockId: BlockId, rowIndex: number): TableRowShowings => {
    const key = tableRowKey(blockId, rowIndex);
    let showings = map.get(key);
    if (showings === undefined) {
      showings = { parts: [], repeats: [] };
      map.set(key, showings);
    }
    return showings;
  };
  for (const page of pages) {
    for (const fragment of page.fragments) {
      if (fragment.kind !== "table") {
        continue;
      }
      const place = pagePlace(page);
      for (
        let rowIndex = 0;
        rowIndex < (fragment.headerRowCount ?? 0);
        rowIndex++
      ) {
        showingsOf(fragment.blockId, rowIndex).repeats.push(place);
      }
      const measure = measureById.get(fragment.blockId);
      const block = tableById.get(fragment.blockId);
      const clips =
        measure?.kind === "table" && block !== undefined
          ? tableFragmentRowClips(
              fragment,
              tableFragmentMeasure({ fragment, block, measure }),
            )
          : undefined;
      for (
        let rowIndex = fragment.fromRow;
        rowIndex < fragment.toRow;
        rowIndex++
      ) {
        showingsOf(fragment.blockId, rowIndex).parts.push({
          place,
          clip: clips?.[rowIndex - fragment.fromRow],
          opening: fragment.opening,
        });
      }
    }
  }
  return map;
}

/**
 * Whether a page paints the line: the display list's text test against the
 * page's part of the row, its cell's own part when the cut runs per cell.
 */
const showsLine = (
  { clip }: TableRowPart,
  { cellIndex, text }: Extract<TableRowFieldLine, { kind: "line" }>,
): boolean =>
  clip === undefined ||
  !isTextOutsideBand(clip.cells?.[cellIndex] ?? clip, text.top, text.bottom);

function tableRowKey(blockId: BlockId, rowIndex: number): string {
  return `${blockId}:${rowIndex}`;
}

type TableRowFieldLineQuery = {
  readonly tableId: BlockId;
  readonly rowIndex: number;
  readonly run: FieldRun;
  readonly opening: TableFragmentOpening | undefined;
};

type AnchorPlaces = {
  readonly blockPage: ReadonlyMap<BlockId, FieldPlace>;
  readonly linePages: ReadonlyMap<BlockId, readonly LineRange[]>;
  readonly tableRowShowings: ReadonlyMap<string, TableRowShowings>;
  readonly tableRowFieldLine: (
    query: TableRowFieldLineQuery,
  ) => TableRowFieldLine | undefined;
  readonly measureById: ReadonlyMap<BlockId, Measure>;
};

/** Where a field is painted. */
type AnchorPlacement =
  /** On one page; absent for a block no page places, which reads page 1. */
  | { readonly kind: "page"; readonly place: FieldPlace | undefined }
  /** In a repeated header row: its own page first, then each repeat. */
  | {
      readonly kind: "repeated";
      readonly places: readonly [FieldPlace, ...FieldPlace[]];
    }
  /** In a split row no part of which holds its line: the row's first page stands in. */
  | {
      readonly kind: "unplaced";
      readonly place: FieldPlace;
      readonly detail: string;
    };

function resolveAnchorPlace(
  field: FieldAnchor,
  {
    blockPage,
    linePages,
    tableRowShowings,
    tableRowFieldLine,
    measureById,
  }: AnchorPlaces,
): AnchorPlacement {
  switch (field.type) {
    case "line": {
      const measure = measureById.get(field.blockId);
      const line =
        measure?.kind === "paragraph"
          ? measure.lines.findIndex(
              ({ fromRun, toRun }) =>
                fromRun <= field.runIndex && field.runIndex <= toRun,
            )
          : -1;
      return {
        kind: "page",
        place:
          linePages
            .get(field.blockId)
            ?.find(({ fromLine, toLine }) => fromLine <= line && line < toLine)
            ?.place ?? blockPage.get(field.blockId),
      };
    }
    case "block":
      return { kind: "page", place: blockPage.get(field.blockId) };
    case "tableRow":
      return tableRowPlacement(field, {
        showings: tableRowShowings.get(
          tableRowKey(field.blockId, field.rowIndex),
        ),
        tableRowFieldLine,
        fallback: blockPage.get(field.blockId),
      });
    default:
      field satisfies never;
      return panic("unhandled field anchor");
  }
}

type TableRowPlacementInputs = Pick<AnchorPlaces, "tableRowFieldLine"> & {
  readonly showings: TableRowShowings | undefined;
  /** The table's first page, for a row no page shows. */
  readonly fallback: FieldPlace | undefined;
};

function tableRowPlacement(
  field: Extract<FieldAnchor, { type: "tableRow" }>,
  { showings, tableRowFieldLine, fallback }: TableRowPlacementInputs,
): AnchorPlacement {
  const first = showings?.parts.at(0);
  if (showings === undefined || first === undefined) {
    return { kind: "page", place: fallback };
  }
  if (showings.repeats.length > 0) {
    return { kind: "repeated", places: [first.place, ...showings.repeats] };
  }
  // A row on one page holds every line in it: no line walk.
  if (showings.parts.length === 1) {
    return { kind: "page", place: first.place };
  }
  // Only a band split between lines shows in parts; each part cuts the band
  // in the geometry of its own opening.
  const line = tableRowFieldLine({
    tableId: field.blockId,
    rowIndex: field.rowIndex,
    run: field.run,
    opening: first.opening,
  });
  if (line === undefined) {
    return {
      kind: "unplaced",
      place: first.place,
      detail: `row ${String(field.rowIndex)} of table ${String(field.blockId)} lays out no line for the field`,
    };
  }
  switch (line.kind) {
    case "clippedAway":
      // Painted on no page: it takes the row's first, as a field in a block
      // no page places reads page 1.
      return { kind: "page", place: first.place };
    case "line": {
      const shown = showings.parts.find((part) => {
        const partLine =
          part.opening === first.opening
            ? line
            : tableRowFieldLine({
                tableId: field.blockId,
                rowIndex: field.rowIndex,
                run: field.run,
                opening: part.opening,
              });
        return partLine?.kind === "line" && showsLine(part, partLine);
      });
      return shown === undefined
        ? {
            kind: "unplaced",
            place: first.place,
            detail: `no part of row ${String(field.rowIndex)} of table ${String(field.blockId)} paints the field's line, ${String(line.text.top)} to ${String(line.text.bottom)}px into the row`,
          }
        : { kind: "page", place: shown.place };
    }
    default:
      line satisfies never;
      return panic("unhandled table row field line");
  }
}

function collectFieldAnchors(block: FlowBlock, out: FieldAnchor[]): void {
  if (block.kind === "paragraph") {
    for (const [runIndex, run] of block.runs.entries()) {
      if (run.kind === "field") {
        out.push({ type: "line", blockId: block.id, runIndex, run });
      }
    }
    return;
  }

  if (block.kind === "table") {
    for (let rowIndex = 0; rowIndex < block.rows.length; rowIndex++) {
      const row = block.rows[rowIndex];
      if (!row) {
        continue;
      }
      const runs: FieldRun[] = [];
      for (const cell of row.cells) {
        for (const child of cell.blocks) {
          collectFieldRuns(child, runs);
        }
      }
      for (const run of runs) {
        out.push({ type: "tableRow", blockId: block.id, rowIndex, run });
      }
    }
    return;
  }

  if (block.kind === "textBox") {
    const runs: FieldRun[] = [];
    for (const child of block.content) {
      collectFieldRuns(child, runs);
    }
    for (const run of runs) {
      out.push({ type: "block", blockId: block.id, run });
    }
  }
}

const measuredFieldTextEqual = (
  a: MeasuredFieldText | undefined,
  b: MeasuredFieldText,
): boolean => {
  switch (b.type) {
    case "fixed":
      return a?.type === "fixed" && a.text === b.text;
    case "perPage":
      return a?.type === "perPage" && a.measureText === b.measureText;
  }
};
