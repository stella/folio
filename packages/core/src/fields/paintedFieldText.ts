/**
 * The text a painter draws for a field run: the text its line was measured at.
 *
 * Every story evaluates its fields once, when it is measured, and each line
 * carries the result (`MeasuredLine.fieldText`). The DOM painter and the
 * display-list builder both paint from here, so neither evaluates a field on
 * its own and neither can draw what layout did not measure. The one thing left
 * to paint time is a `perPage` field's value on the page it is drawn on.
 */

import { paintsLineEdgeSpaces } from "../internal/lineEdgeSpaces";
import type {
  FieldRun,
  MeasuredFieldText,
  MeasuredLine,
  Page,
  ParagraphBlock,
} from "../layout-engine/types";
import type { NumberFormat } from "../types/document";
import { trailingSpaceStart } from "../utils/trailingText";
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

/**
 * One line's field runs, by the run object a painter holds, to the text the
 * line was measured at. A painter's slice of a line keeps each field run as
 * the block's own object, so the lookup survives slicing.
 */
export type LineFieldText = ReadonlyMap<FieldRun, MeasuredFieldText>;

export const lineFieldText = (
  block: ParagraphBlock,
  line: MeasuredLine,
): LineFieldText => {
  const fields = new Map<FieldRun, MeasuredFieldText>();
  for (const [runIndex, text] of line.fieldText ?? []) {
    const run = block.runs[runIndex];
    if (run?.kind === "field") {
      fields.set(
        run,
        runIndex === line.toRun || hangsAfter(block, line, runIndex)
          ? atLineEnd(run, text)
          : text,
      );
    }
  }
  return fields;
};

/** Whether a line has nothing after a run but spaces that hang past its end. */
const hangsAfter = (
  { runs }: ParagraphBlock,
  { toRun, toChar }: MeasuredLine,
  runIndex: number,
): boolean => {
  for (let index = toRun; index > runIndex; index -= 1) {
    const run = runs[index];
    if (run?.kind !== "text" || paintsLineEdgeSpaces(run)) return false;
    const text = index === toRun ? run.text.slice(0, toChar) : run.text;
    if (trailingSpaceStart(text) > 0) return false;
  }
  return true;
};

/** A line's last field without the spaces that hang past the line's end. */
const atLineEnd = (
  run: FieldRun,
  measured: MeasuredFieldText,
): MeasuredFieldText => {
  if (measured.type !== "fixed" || paintsLineEdgeSpaces(run)) {
    return measured;
  }
  const end = trailingSpaceStart(measured.text);
  return end === 0 || end === measured.text.length
    ? measured
    : { ...measured, text: measured.text.slice(0, end) };
};

/** The piece of its text a line shows of a field that wraps. */
export const shownFieldPiece = (
  run: FieldRun,
  fields: LineFieldText | undefined,
) => {
  const measured = fields?.get(run);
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
  const measured = fields?.get(run);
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
