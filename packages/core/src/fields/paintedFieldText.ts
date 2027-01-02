/**
 * The text a painter draws for a field run: the text its line was measured at.
 *
 * Every story evaluates its fields once, when it is measured, and each line
 * carries the result (`MeasuredLine.fieldText`). The DOM painter and the
 * display-list builder both paint from here, so neither evaluates a field on
 * its own and neither can draw what layout did not measure. The one thing left
 * to paint time is a `perPage` field's value on the page it is drawn on.
 */

import {
  isFieldLaidOutAsText,
  showsOnlyBlanks,
} from "../layout-engine/measure/fieldResultText";
import type {
  FieldRun,
  MeasuredFieldText,
  MeasuredLine,
  Page,
  ParagraphBlock,
} from "../layout-engine/types";
import type { NumberFormat } from "../types/document";
import { evaluateFieldInstruction } from "./evaluateField";
import { DEFAULT_FIELD_CLOCK } from "./fieldClock";
import type { FieldContext } from "./fieldContext";
import type {
  RunningStyleContext,
  RunningStyleReferences,
} from "./runningStyleReferences";

/**
 * Held only by a context `layoutPageFieldContext` built: no other module can
 * name the key, so a page's field context has one owner.
 */
const LAID_OUT_PAGE: unique symbol = Symbol("laidOutPage");

/** The page a field is painted on, which is all a `perPage` field reads. */
export type PageFieldContext = {
  readonly [LAID_OUT_PAGE]: true;
  readonly pageNumber: number;
  readonly pageNumberFormat?: NumberFormat;
  readonly totalPages: number;
  readonly sectionPages?: number;
  readonly runningStyle?: RunningStyleContext;
};

type LayoutPageFieldContextOptions = {
  readonly page: Page;
  readonly totalPages: number;
  /** Section index -> its page count, for `SECTIONPAGES`. */
  readonly sectionPageCounts: ReadonlyMap<number, number>;
  readonly runningStyleReferences: RunningStyleReferences | undefined;
};

/** The page context fields on a laid-out page are painted with. */
export const layoutPageFieldContext = ({
  page,
  totalPages,
  sectionPageCounts,
  runningStyleReferences,
}: LayoutPageFieldContextOptions): PageFieldContext => {
  const sectionPages = sectionPageCounts.get(page.sectionIndex ?? 0);
  return {
    [LAID_OUT_PAGE]: true,
    pageNumber: page.logicalNumber,
    ...(page.logicalNumberFormat === undefined
      ? {}
      : { pageNumberFormat: page.logicalNumberFormat }),
    totalPages,
    ...(sectionPages === undefined ? {} : { sectionPages }),
    ...(runningStyleReferences === undefined
      ? {}
      : {
          runningStyle: {
            page: page.number,
            references: runningStyleReferences,
          },
        }),
  };
};

/** The page fields alone, of a context that carries more. */
export const pageFieldsOf = ({
  pageNumber,
  pageNumberFormat,
  totalPages,
  sectionPages,
  runningStyle,
}: PageFieldContext): PageFieldContext => ({
  [LAID_OUT_PAGE]: true,
  pageNumber,
  ...(pageNumberFormat === undefined ? {} : { pageNumberFormat }),
  totalPages,
  ...(sectionPages === undefined ? {} : { sectionPages }),
  ...(runningStyle === undefined ? {} : { runningStyle }),
});

/** What a line shows of a field run. */
export type LineField = {
  readonly measured: MeasuredFieldText;
  /** Where the shown text starts in the field's whole text. */
  readonly from: number;
  /** Laid out as text, whose spaces hang at a line's edge, or as one box. */
  readonly layout: "text" | "box";
};

/**
 * One line's field runs, by the run object a painter holds, to the text the
 * line was measured at. A painter's slice of a line keeps each field run as
 * the block's own object, so the lookup survives slicing.
 */
export type LineFieldText = ReadonlyMap<FieldRun, LineField>;

export const lineFieldText = (
  block: ParagraphBlock,
  line: MeasuredLine,
): LineFieldText => {
  const fields = new Map<FieldRun, LineField>();
  if (line.fieldText === undefined) return fields;
  const isBlank = showsOnlyBlanks(block.runs, (run, index) =>
    wholeTextOf(line.fieldText?.get(index), run),
  );
  for (const [runIndex, measured] of line.fieldText) {
    const run = block.runs[runIndex];
    if (run?.kind !== "field") continue;
    fields.set(run, {
      measured,
      from: measured.type === "fixed" ? (measured.piece?.from ?? 0) : 0,
      layout: !isBlank && isFieldLaidOutAsText(run, measured) ? "text" : "box",
    });
  }
  return fields;
};

/** A field's whole settled text, unless it wraps: a blank one never does. */
const wholeTextOf = (
  measured: MeasuredFieldText | undefined,
  run: FieldRun,
): string | undefined => {
  if (measured === undefined) return run.fallback;
  return measured.type === "fixed" && measured.piece === undefined
    ? measured.text
    : undefined;
};

/** The piece of its text a line shows of a field that wraps. */
export const shownFieldPiece = (
  run: FieldRun,
  fields: LineFieldText | undefined,
) => {
  const measured = fields?.get(run)?.measured;
  return measured?.type === "fixed" ? measured.piece : undefined;
};

const NO_BOOKMARK_PAGES: FieldContext["bookmarkPages"] = new Map();
const NO_BOOKMARK_TEXT: ReadonlyMap<string, string> = new Map();
const NO_SEQ_VALUES: ReadonlyMap<number, number> = new Map();

/**
 * What `run` paints on `page`. A field its line does not name was measured at
 * its cached result, so it paints that.
 */
export const paintedFieldText = (
  run: FieldRun,
  fields: LineFieldText | undefined,
  page: PageFieldContext,
): string => {
  const measured = fields?.get(run)?.measured;
  if (measured === undefined) {
    return run.fallback ?? "";
  }
  switch (measured.type) {
    case "fixed":
      return measured.text;
    case "perPage":
      return evaluateFieldInstruction(
        run.instruction || run.fieldType,
        {
          pageNumber: page.pageNumber,
          ...(page.pageNumberFormat === undefined
            ? {}
            : { pageNumberFormat: page.pageNumberFormat }),
          totalPages: page.totalPages,
          ...(page.sectionPages === undefined
            ? {}
            : { sectionPages: page.sectionPages }),
          ...(page.runningStyle === undefined
            ? {}
            : { runningStyle: page.runningStyle }),
          bookmarkPages: NO_BOOKMARK_PAGES,
          bookmarkText: NO_BOOKMARK_TEXT,
          seqValues: NO_SEQ_VALUES,
          // Page numbers, page formulas and running style references read no
          // clock: every clock field is `fixed`.
          clock: DEFAULT_FIELD_CLOCK,
        },
        {
          fallback: run.fallback ?? "",
          ...(run.pmStart === undefined ? {} : { instanceId: run.pmStart }),
          ...(run.formula === undefined ? {} : { formula: run.formula }),
        },
      );
  }
};
