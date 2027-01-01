import { panic } from "better-result";

import {
  computePageNumber,
  getFormatSwitch,
  parseFieldInstruction,
} from "../docx/fieldParser";
import type { ParsedFieldInstruction } from "../docx/fieldParser";
import { collectFieldRuns } from "../layout-engine/fieldRuns";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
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
import type { NoteStoryKey } from "../types/editor-story";
import { maxOf } from "../utils/extremes";
import { evaluateField } from "./evaluateField";
import type { FieldClock } from "./fieldClock";
import type { FieldContext } from "./fieldContext";
import { type FieldPlace, type FlowPlaces, pagePlace } from "./flowPlaces";
import { evaluateFieldFormula } from "./formulaField";
import {
  runningStyleReferenceMeasureText,
  type RunningStyleReferences,
} from "./runningStyleReferences";

/** Layout-derived inputs shared by every field, regardless of its position. */
export type SharedFieldInputs = {
  totalPages: number;
  bookmarkPages: FieldContext["bookmarkPages"];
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
  /** Where the finished layout places the body's paragraphs. */
  readonly places: Pick<FlowPlaces, "of" | "paragraphs">;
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
  places,
  shared,
}: ResolveFieldValuesOptions): ResolvedFieldValues {
  const values = new Map<number, MeasuredFieldText>();
  const unplaced: UnplacedField[] = [];
  let changed = false;

  for (const paragraph of places.paragraphs()) {
    for (const run of paragraph.block.runs) {
      if (run.kind !== "field" || run.pmStart === undefined) {
        continue;
      }
      const placement = places.of(paragraph, run);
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
        !measuredFieldTextEqual(
          measured,
          measuredFieldText(run, NO_FIELD_VALUES),
        )
      ) {
        changed = true;
      }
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
    bookmarkPages: NO_BOOKMARK_PAGES,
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

/** A value that only repeats the saved result hides what the result hides. */
const withoutHiddenText = (run: FieldRun, text: string): string =>
  text === run.partlyHiddenResult ? (run.fallback ?? "") : text;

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
  return { type: "fixed", text: withoutHiddenText(run, text) };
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

const NO_BOOKMARK_PAGES: FieldContext["bookmarkPages"] = new Map();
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
    bookmarkPages: inputs?.bookmarkPages ?? NO_BOOKMARK_PAGES,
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
        : { type: "fixed", text: withoutHiddenText(run, text) },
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
