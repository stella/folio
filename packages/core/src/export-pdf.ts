/**
 * `.docx` to PDF, with no browser and no second painter.
 *
 * The chain is four steps and no shortcuts: paginate headlessly, build the
 * display list, hand the display list to the PDF backend, return the bytes.
 * The editor's DOM backend consumes the same display list from the same
 * builder, so the exported page and the displayed page cannot be laid out by
 * two different sets of rules.
 *
 * ## One font source, two consumers
 *
 * Measurement and embedding read the same {@link HeadlessFontSource}. Laying
 * out against one face and embedding another is the subtle version of the
 * divergence this design exists to prevent: the pagination would be right for
 * a font the reader never sees.
 *
 * ## Determinism
 *
 * `exportDocxToPdf(bytes, options)` is a pure function of its arguments.
 * `options.timestamp` is required rather than defaulted, the same contract
 * `compareDocx` uses, so a caller cannot get nondeterministic output by
 * omission. It is also the instant `DATE` and `TIME` fields are read at, in
 * `options.timeZone` and `options.locale`, whose defaults are fixed values
 * rather than the process's.
 */

import { Result, TaggedError, type TaggedErrorClass } from "better-result";

import { survivingComments } from "@stll/docx-core/ops";

import type { CellTextMode } from "./display-list/build/buildContext";
import { buildDisplayList } from "./display-list/build/buildDisplayList";
import { displayCommentsFrom } from "./display-list/build/commentAnnotations";
import { readVectorPicture } from "./display-list/build/vectorPicture";
import { selectDisplayPages } from "./display-list/selectDisplayPages";
import type {
  DisplayFontFace,
  DisplayList,
  DisplayMetadata,
} from "./display-list/types";
import {
  buildPdfExportFidelityReport,
  type PdfExportDiagnostics,
  type PdfExportFidelityReport,
} from "./export-pdf-fidelity";
import {
  createFieldClock,
  DEFAULT_FIELD_LOCALE,
  DEFAULT_FIELD_TIME_ZONE,
  type FieldClock,
} from "./fields/fieldClock";
import { installHeadlessMeasureProvider } from "./fonts/headlessMeasure";
import type {
  HeadlessFontRequest,
  HeadlessFontSource,
  HeadlessFontSubstitution,
} from "./fonts/headlessMeasure";
import { layoutDocxHeadless } from "./headless-layout";
import type { HeadlessLayoutGap } from "./headless-layout";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "./layout-engine/measure/measureProvider";
import { MAX_PDF_DOCUMENT_PNG_PIXELS, MAX_PDF_PNG_PIXELS } from "./pdf/images";
import { convertTiffToPng } from "./pdf/tiff";
import { writePdf } from "./pdf/writePdf";
import type { DocxInput } from "./utils/docxInput";

const ExportPdfErrorBase: TaggedErrorClass<"ExportPdfError"> =
  TaggedError("ExportPdfError");

export class ExportPdfError extends ExportPdfErrorBase<{
  message: string;
  cause?: unknown;
}> {}

export type ExportDocxToPdfOptions = {
  /** Supplies face binaries for measurement and for embedding alike. */
  readonly fonts: HeadlessFontSource;
  /**
   * ISO-8601 instant stamped as the PDF's creation and modification date.
   * Required rather than defaulted so a caller cannot get a nondeterministic
   * document by omission; pass the source package's own timestamp or a fixed
   * epoch.
   */
  readonly timestamp: string;
  /**
   * IANA time zone `DATE` and `TIME` fields read `timestamp` in. Defaults to
   * `UTC`, never to the process's zone.
   */
  readonly timeZone?: string;
  /**
   * BCP 47 locale a `DATE` or `TIME` field without a `\@` picture is written
   * in. Defaults to `en-US`, never to the process's locale.
   */
  readonly locale?: string;
  readonly metadata?: DisplayMetadata;
  readonly producer?: string;
  /**
   * 0-based indices of the pages to write, in order. Links and outline
   * entries to other pages are dropped. Omit for every page.
   */
  readonly pages?: readonly number[];
};

export type ExportDocxToPdfResult = PdfExportDiagnostics & {
  readonly bytes: Uint8Array;
  readonly pageCount: number;
  /** Layout and measurement diagnostics cover the document. Painting and
   * embedding diagnostics cover the selected pages. No reported loss does
   * not establish visual equivalence. */
  readonly fidelity: PdfExportFidelityReport;
};

const toFontRequest = ({
  family,
  weight,
  italic,
  fallbacks,
  generic,
}: DisplayFontFace): HeadlessFontRequest => ({
  family,
  bold: weight >= 700,
  italic,
  fallbacks: [...fallbacks, generic],
});

/**
 * Exports run one at a time.
 *
 * The measurement provider is process-wide, and an export must install its own
 * fonts across an `await`. Two overlapping exports would otherwise interleave:
 * the second replaces the first's provider, the first resumes and measures
 * against the second's fonts, then restores the provider while the second is
 * still running. Serialising is the honest fix while the provider is ambient;
 * threading it explicitly through the layout call would remove the need, and
 * is the larger change this defers to.
 */
let exportQueue: Promise<unknown> = Promise.resolve();

const runExclusively = <T>(run: () => Promise<T>): Promise<T> => {
  const previous = exportQueue;
  const current = previous.then(run, run);
  // Keep the chain alive after a rejection: the next caller must still run.
  exportQueue = current.then(
    () => undefined,
    () => undefined,
  );
  return current;
};

export type BuildDocxDisplayListOptions = {
  /** Supplies face binaries for measurement. */
  readonly fonts: HeadlessFontSource;
  /** The instant, zone and locale `DATE` and `TIME` fields are read with. */
  readonly clock: FieldClock;
  readonly metadata?: DisplayMetadata;
};

export type BuildDocxDisplayListResult = {
  /** The pages every backend paints: the PDF writer, the DOM and HTML backends. */
  readonly list: DisplayList;
  /** Stories the headless pipeline does not paginate. */
  readonly layoutGaps: readonly HeadlessLayoutGap[];
  /** Faces measured with a stand-in. */
  readonly measurementSubstitutions: readonly HeadlessFontSubstitution[];
};

/**
 * Lay a package out headlessly and build its display list: the one structure
 * the PDF writer and the DOM backend both paint. Runs one at a time with
 * every other headless build and export, for the reason
 * {@link runExclusively} gives.
 */
export const buildDocxDisplayList = (
  input: DocxInput,
  options: BuildDocxDisplayListOptions,
): Promise<Result<BuildDocxDisplayListResult, ExportPdfError>> =>
  buildForTarget(input, options, "interactive");

const buildForTarget = (
  input: DocxInput,
  options: BuildDocxDisplayListOptions,
  cellTextMode: CellTextMode,
): Promise<Result<BuildDocxDisplayListResult, ExportPdfError>> =>
  runExclusively(async () => {
    // A caller that also has an editor open must get its canvas backend back
    // on every exit path, including a throw.
    const callerProvider = getMeasureProvider();
    try {
      return await buildWithHeadlessProvider(input, cellTextMode, options);
    } finally {
      setMeasureProvider(callerProvider);
    }
  });

export const exportDocxToPdf = async (
  input: DocxInput,
  options: ExportDocxToPdfOptions,
): Promise<Result<ExportDocxToPdfResult, ExportPdfError>> => {
  const clock = createFieldClock({
    instant: new Date(Date.parse(options.timestamp)),
    timeZone: options.timeZone ?? DEFAULT_FIELD_TIME_ZONE,
    locale: options.locale ?? DEFAULT_FIELD_LOCALE,
  });
  if (clock.isErr()) {
    return Result.err(
      new ExportPdfError({
        message: `timestamp, timeZone or locale is invalid: ${clock.error.message}`,
        cause: clock.error,
      }),
    );
  }
  const built = await buildForTarget(
    input,
    {
      fonts: options.fonts,
      clock: clock.value,
      ...(options.metadata === undefined ? {} : { metadata: options.metadata }),
    },
    "print",
  );
  if (built.isErr()) return Result.err(built.error);
  const list =
    options.pages === undefined
      ? built.value.list
      : selectDisplayPages(built.value.list, options.pages);

  const written = await writeDisplayListPdf(list, options);
  if (written.isErr()) return Result.err(written.error);

  const diagnostics = {
    unsupported: [...list.unsupported, ...written.value.unsupported],
    layoutGaps: built.value.layoutGaps,
    measurementSubstitutions: built.value.measurementSubstitutions,
    embeddingSubstitutions: written.value.embeddingSubstitutions,
    unencodable: written.value.unencodable,
  } satisfies PdfExportDiagnostics;

  return Result.ok({
    bytes: written.value.bytes,
    pageCount: written.value.pageCount,
    ...diagnostics,
    fidelity: buildPdfExportFidelityReport(diagnostics),
  });
};

export type WriteDisplayListPdfOptions = Pick<
  ExportDocxToPdfOptions,
  "fonts" | "timestamp" | "producer"
>;

export type WriteDisplayListPdfResult = Pick<
  ExportDocxToPdfResult,
  | "bytes"
  | "pageCount"
  | "embeddingSubstitutions"
  | "unencodable"
  | "unsupported"
>;

/**
 * Write a display list built by {@link buildDocxDisplayList} (or narrowed by
 * `selectDisplayPages`) as a PDF, embedding faces from the same source the
 * layout measured with.
 */
export const writeDisplayListPdf = async (
  list: DisplayList,
  options: WriteDisplayListPdfOptions,
): Promise<Result<WriteDisplayListPdfResult, ExportPdfError>> => {
  const written = await writePdf(list, {
    fonts: { load: (face) => options.fonts.load(toFontRequest(face)) },
    timestamp: options.timestamp,
    ...(options.producer === undefined ? {} : { producer: options.producer }),
  });
  if (written.isErr()) {
    return Result.err(
      new ExportPdfError({
        message: written.error.message,
        cause: written.error,
      }),
    );
  }
  return Result.ok({
    bytes: written.value.bytes,
    pageCount: list.pages.length,
    embeddingSubstitutions: written.value.substitutions,
    unencodable: written.value.unencodable,
    unsupported: written.value.unsupported,
  });
};

const buildWithHeadlessProvider = async (
  input: DocxInput,
  cellTextMode: CellTextMode,
  options: BuildDocxDisplayListOptions,
): Promise<Result<BuildDocxDisplayListResult, ExportPdfError>> => {
  const headless = installHeadlessMeasureProvider(options.fonts);

  const laidOut = await layoutDocxHeadless(input, {
    pageGap: 0,
    clock: options.clock,
  });
  if (laidOut.isErr()) {
    return Result.err(
      new ExportPdfError({
        message: laidOut.error.message,
        cause: laidOut.error,
      }),
    );
  }

  const tiffPixelBudget = { remainingPixels: MAX_PDF_DOCUMENT_PNG_PIXELS };
  const list = buildDisplayList({
    cellTextMode,
    splitRowText: "visible",
    splitFootnoteText: "visible",
    layout: laidOut.value.layout,
    blockLookup: laidOut.value.blockLookup,
    // Without these the producer must assume every render-option construct
    // might be present, and reports a gap for a document that has none.
    documentFeatures: laidOut.value.documentFeatures,
    // The page furniture the layout does not carry: page borders, the
    // watermark, the header and footer stories, the footnote bodies. An export
    // that omits them prints the body of a page rather than the page.
    ...laidOut.value.furniture,
    embeddedFonts: laidOut.value.embeddedFonts,
    readVectorPicture,
    readTiffImage: (bytes) => {
      const converted = convertTiffToPng(bytes, {
        budget: tiffPixelBudget,
        maxPixels: MAX_PDF_PNG_PIXELS,
      });
      return converted.isOk()
        ? {
            format: "png",
            bytes: converted.value.bytes,
            pixelWidth: converted.value.pixelWidth,
            pixelHeight: converted.value.pixelHeight,
          }
        : { reason: converted.error.message };
    },
    ...(laidOut.value.document.package.document.comments === undefined
      ? {}
      : {
          comments: displayCommentsFrom(
            survivingComments(laidOut.value.document),
          ),
        }),
    ...(options.metadata === undefined ? {} : { metadata: options.metadata }),
  });

  return Result.ok({
    list,
    layoutGaps: laidOut.value.unsupported,
    measurementSubstitutions: headless.substitutions(),
  });
};
