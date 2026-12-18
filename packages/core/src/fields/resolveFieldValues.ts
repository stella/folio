import {
  computePageNumber,
  getFormatSwitch,
  parseFieldInstruction,
} from "../docx/fieldParser";
import type { ParsedFieldInstruction } from "../docx/fieldParser";
import { measuredFieldText } from "../layout-engine/measure/paragraphMeasureShared";
import type {
  BlockId,
  FieldFormulaPart,
  FieldRun,
  FieldTextValues,
  FlowBlock,
  MeasuredFieldText,
  Page,
} from "../layout-engine/types";
import type { NumberFormat } from "../types/document";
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

type BlockLocation = {
  page: number;
  pageFormat?: NumberFormat;
  sectionIndex: number;
};
type FieldAnchor =
  | { type: "block"; blockId: BlockId; run: FieldRun }
  | { type: "tableRow"; blockId: BlockId; rowIndex: number; run: FieldRun };

export type ResolvedFieldValues = {
  /** Field run `pmStart` -> its text, evaluated for the page it lands on. */
  values: Map<number, MeasuredFieldText>;
  /**
   * True when at least one field resolved to text, or to a kind, that differs
   * from what it was measured at without values (its cached result, painted
   * once). The driver uses this to skip re-layout when nothing moved.
   */
  changed: boolean;
};

/**
 * Resolve every field run to its display value against a finished layout, keyed
 * by the run's `pmStart`. Each field is evaluated for the page its top-level
 * block lands on (fields inside a table/text box take that container's page).
 * Feed `values` back into `measureBlocks({ fieldValues })`: each measured line
 * carries its fields' text, which every painter draws; a page-number field
 * draws its value for the page the line lands on.
 */
export function resolveFieldValues(
  blocks: readonly FlowBlock[],
  pages: readonly Page[],
  shared: SharedFieldInputs,
): ResolvedFieldValues {
  const blockPage = buildBlockPageMap(pages);
  const tableRowPage = buildTableRowPageMap(pages);
  const fields: FieldAnchor[] = [];
  for (const block of blocks) {
    collectFieldAnchors(block, block.id, fields);
  }
  const values = new Map<number, MeasuredFieldText>();
  let changed = false;

  for (const field of fields) {
    const run = field.run;
    if (run.pmStart === undefined) {
      continue;
    }
    const location = resolveAnchorLocation(field, blockPage, tableRowPage);
    const sectionPages = location
      ? shared.sectionPageCounts.get(location.sectionIndex)
      : undefined;
    const context: FieldContext = {
      pageNumber: location?.page ?? 1,
      ...(location?.pageFormat === undefined
        ? {}
        : { pageNumberFormat: location.pageFormat }),
      totalPages: shared.totalPages,
      bookmarkPages: shared.bookmarkPages,
      bookmarkText: shared.bookmarkText,
      seqValues: shared.seqValues,
      clock: shared.clock,
      ...(sectionPages === undefined ? {} : { sectionPages }),
    };
    const parsed = parseFieldInstruction(run.instruction || run.fieldType);
    const value = evaluateField(parsed, context, {
      fallback: run.fallback ?? "",
      instanceId: run.pmStart,
      ...(run.fldLock ? { locked: true } : {}),
      ...(run.formula === undefined ? {} : { formula: run.formula }),
    });
    const measured: MeasuredFieldText = readsPage(run, parsed)
      ? { type: "perPage", measureText: value }
      : { type: "fixed", text: value };
    values.set(run.pmStart, measured);
    if (!measuredFieldTextEqual(measured, measuredFieldText(run, undefined))) {
      changed = true;
    }
  }

  return { values, changed };
}

const EMPTY_STRING_NUMBER: ReadonlyMap<string, number> = new Map();
const EMPTY_STRING_STRING: ReadonlyMap<string, string> = new Map();
const EMPTY_NUMBER_NUMBER: ReadonlyMap<number, number> = new Map();

const PER_PAGE_FIELD_TYPES: ReadonlySet<ParsedFieldInstruction["type"]> =
  new Set(["PAGE", "NUMPAGES", "SECTIONPAGES"]);

/**
 * Whether a field paints its value for the page it is drawn on rather than
 * once: page numbers and page formulas, unless locked. The painter evaluates
 * only these, from the page facts alone.
 */
const readsPage = (run: FieldRun, parsed: ParsedFieldInstruction): boolean =>
  !run.fldLock &&
  (run.formula !== undefined || PER_PAGE_FIELD_TYPES.has(parsed.type));

/** The stories laid out once and painted wherever they fall. */
export const PAINTED_STORY = {
  /** Runs under the page's heading: `STYLEREF` reads the page it is drawn on. */
  furniture: "furniture",
  /** Like the body, a note keeps a `STYLEREF` field's cached result. */
  note: "note",
} as const;

type StoryFieldValuesOptions = {
  readonly blocks: readonly FlowBlock[];
  readonly story: (typeof PAINTED_STORY)[keyof typeof PAINTED_STORY];
  /** Page-number fields reserve this page count's width. */
  readonly pageCount: number;
  readonly clock: FieldClock;
  readonly inputs?: Partial<StoryFieldInputs>;
};

/**
 * The text of each field in a header, footer or note story, laid out once but
 * painted wherever it falls, with that page's number. Page-number fields
 * (PAGE/NUMPAGES/SECTIONPAGES) are reserved at the width of the largest page
 * (`pageCount`) so a multi-digit number on a later page can't wrap differently
 * than the single layout. A header or footer STYLEREF reserves space for the
 * running heading. `pageCount` can use the prior render's count until the body
 * is re-laid-out. Every other field is evaluated once here, and painted as
 * measured.
 */
export function buildStoryFieldValues({
  blocks,
  story,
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
    if (
      story === PAINTED_STORY.furniture &&
      parsed.type === "STYLEREF" &&
      !run.fldLock
    ) {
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
function buildBlockPageMap(
  pages: readonly Page[],
): Map<BlockId, BlockLocation> {
  const map = new Map<BlockId, BlockLocation>();
  for (const page of pages) {
    for (const fragment of page.fragments) {
      if (!map.has(fragment.blockId)) {
        map.set(fragment.blockId, {
          page: page.logicalNumber,
          ...(page.logicalNumberFormat === undefined
            ? {}
            : { pageFormat: page.logicalNumberFormat }),
          sectionIndex: page.sectionIndex ?? 0,
        });
      }
    }
  }
  return map;
}

function buildTableRowPageMap(
  pages: readonly Page[],
): Map<string, BlockLocation> {
  const map = new Map<string, BlockLocation>();
  for (const page of pages) {
    for (const fragment of page.fragments) {
      if (fragment.kind !== "table") {
        continue;
      }
      for (
        let rowIndex = fragment.fromRow;
        rowIndex < fragment.toRow;
        rowIndex++
      ) {
        const key = tableRowKey(fragment.blockId, rowIndex);
        if (!map.has(key)) {
          map.set(key, {
            page: page.logicalNumber,
            ...(page.logicalNumberFormat === undefined
              ? {}
              : { pageFormat: page.logicalNumberFormat }),
            sectionIndex: page.sectionIndex ?? 0,
          });
        }
      }
    }
  }
  return map;
}

function tableRowKey(blockId: BlockId, rowIndex: number): string {
  return `${blockId}:${rowIndex}`;
}

function resolveAnchorLocation(
  field: FieldAnchor,
  blockPage: ReadonlyMap<BlockId, BlockLocation>,
  tableRowPage: ReadonlyMap<string, BlockLocation>,
): BlockLocation | undefined {
  if (field.type === "block") {
    return blockPage.get(field.blockId);
  }
  return (
    tableRowPage.get(tableRowKey(field.blockId, field.rowIndex)) ??
    blockPage.get(field.blockId)
  );
}

function collectFieldAnchors(
  block: FlowBlock,
  topLevelId: BlockId,
  out: FieldAnchor[],
): void {
  if (block.kind === "paragraph") {
    for (const run of block.runs) {
      if (run.kind === "field") {
        out.push({ type: "block", blockId: topLevelId, run });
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
      for (const cell of row.cells) {
        for (const child of cell.blocks) {
          collectTableRowFieldAnchors(child, block.id, rowIndex, out);
        }
      }
    }
    return;
  }

  if (block.kind === "textBox") {
    for (const child of block.content) {
      collectFieldAnchors(child, topLevelId, out);
    }
  }
}

function collectTableRowFieldAnchors(
  block: FlowBlock,
  tableId: BlockId,
  rowIndex: number,
  out: FieldAnchor[],
): void {
  if (block.kind === "paragraph") {
    for (const run of block.runs) {
      if (run.kind === "field") {
        out.push({ type: "tableRow", blockId: tableId, rowIndex, run });
      }
    }
    return;
  }

  if (block.kind === "table") {
    for (const row of block.rows) {
      for (const cell of row.cells) {
        for (const child of cell.blocks) {
          collectTableRowFieldAnchors(child, tableId, rowIndex, out);
        }
      }
    }
    return;
  }

  if (block.kind === "textBox") {
    for (const child of block.content) {
      collectTableRowFieldAnchors(child, tableId, rowIndex, out);
    }
  }
}

function collectFieldRuns(block: FlowBlock, out: FieldRun[]): void {
  if (block.kind === "paragraph") {
    for (const run of block.runs) {
      if (run.kind === "field") {
        out.push(run);
      }
    }
  } else if (block.kind === "table") {
    for (const row of block.rows) {
      for (const cell of row.cells) {
        for (const cellBlock of cell.blocks) {
          collectFieldRuns(cellBlock, out);
        }
      }
    }
  } else if (block.kind === "textBox") {
    for (const child of block.content) {
      collectFieldRuns(child, out);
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
