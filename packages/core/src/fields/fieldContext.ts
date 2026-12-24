import type { NumberFormat } from "../types/document";
import type { FieldClock } from "./fieldClock";
import type { RunningStyleContext } from "./runningStyleReferences";

/** The page a bookmark lands on, as a PAGE field there numbers it. */
export type BookmarkPage = {
  readonly number: number;
  /** The section's format, for a PAGEREF without a format switch. */
  readonly format?: NumberFormat;
};

/**
 * Resolution context for evaluating dynamic DOCX fields against a laid-out
 * document. Built once per layout pass (see the field-resolution pass) and
 * consumed by {@link evaluateField}. All position-dependent values
 * (page numbers, bookmark pages, SEQ counters) are resolved against the current
 * layout so a field paints the same value its width was measured against.
 */
export type FieldContext = {
  /** 1-indexed page the field is on (PAGE). */
  pageNumber: number;
  /** OOXML section-level format used when PAGE has no explicit format switch. */
  pageNumberFormat?: NumberFormat;
  /** Total pages in the document (NUMPAGES). */
  totalPages: number;
  /** Pages in the field's current section (SECTIONPAGES); omit until the
   *  per-section page counts are available, in which case the field falls back. */
  sectionPages?: number;
  /** Bookmark by `bookmarkKey` -> page it lands on (PAGEREF). */
  bookmarkPages: ReadonlyMap<string, BookmarkPage>;
  /** Bookmark name -> resolved display text (REF). */
  bookmarkText: ReadonlyMap<string, string>;
  /** Field instance id (the run's `pmStart`) -> precomputed SEQ value. */
  seqValues: ReadonlyMap<number, number>;
  /** Body text indexed by physical page for header/footer STYLEREF. */
  runningStyle?: RunningStyleContext;
  /** Clock for DATE/TIME-family fields; passed in so evaluation stays pure. */
  clock: FieldClock;
};
