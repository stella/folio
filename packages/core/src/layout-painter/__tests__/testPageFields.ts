import {
  layoutPageFieldContext,
  type PageFieldContext,
} from "../../fields/paintedFieldText";
import type { RunningStyleReferences } from "../../fields/runningStyleReferences";
import type { NumberFormat } from "../../types/document";

type TestPageFieldsOptions = {
  /** Default 1. */
  readonly pageNumber?: number;
  /** Default 1. */
  readonly totalPages?: number;
  readonly pageNumberFormat?: NumberFormat;
  /** The page count of the page's section. */
  readonly sectionPages?: number;
  readonly runningStyleReferences?: RunningStyleReferences;
};

const NO_MARGINS = { top: 0, right: 0, bottom: 0, left: 0 };
const LETTER_PX = { w: 816, h: 1056 };

/**
 * The field context of a page a painter test paints without laying it out,
 * built by its one owner from a page that holds nothing.
 */
export const testPageFields = ({
  pageNumber = 1,
  totalPages = 1,
  pageNumberFormat,
  sectionPages,
  runningStyleReferences,
}: TestPageFieldsOptions = {}): PageFieldContext =>
  layoutPageFieldContext({
    page: {
      number: pageNumber,
      logicalNumber: pageNumber,
      ...(pageNumberFormat === undefined
        ? {}
        : { logicalNumberFormat: pageNumberFormat }),
      sectionIndex: 0,
      fragments: [],
      margins: NO_MARGINS,
      size: LETTER_PX,
    },
    totalPages,
    sectionPageCounts:
      sectionPages === undefined ? new Map() : new Map([[0, sectionPages]]),
    runningStyleReferences,
  });
