import type { DisplayUnsupported } from "./display-list/types";
import { UNSUPPORTED_CONSTRUCT } from "./display-list/unsupportedConstructs";
import type { HeadlessFontSubstitution } from "./fonts/headlessMeasure";
import type { HeadlessLayoutGap } from "./headless-layout";
import type { PdfSubstitution, PdfUnencodable } from "./pdf/writePdf";

export type PdfExportDiagnostics = {
  /** Constructs the display list or the PDF could not represent. */
  readonly unsupported: readonly DisplayUnsupported[];
  /** Stories the headless pipeline does not paginate. */
  readonly layoutGaps: readonly HeadlessLayoutGap[];
  /** Faces measured with a stand-in. */
  readonly measurementSubstitutions: readonly HeadlessFontSubstitution[];
  /** Faces embedded as a stand-in. */
  readonly embeddingSubstitutions: readonly PdfSubstitution[];
  /** Code points painted as `.notdef` because no supplied face covers them. */
  readonly unencodable: readonly PdfUnencodable[];
};

type DiagnosticKind = keyof PdfExportDiagnostics;
type Severity = "approximate" | "degraded";

const SEVERITY = {
  unsupported: "degraded",
  layoutGaps: "degraded",
  unencodable: "degraded",
  measurementSubstitutions: "approximate",
  embeddingSubstitutions: "approximate",
} satisfies Record<DiagnosticKind, Severity>;

/** Only reported issues are visible here. A clean report cannot establish visual equivalence. */
export type PdfExportFidelityReport = {
  readonly status: "no-reported-loss" | Severity;
  readonly counts: Readonly<Record<DiagnosticKind, number>>;
};

const isDiagnosticKind = (key: string): key is DiagnosticKind =>
  Object.hasOwn(SEVERITY, key);

export const buildPdfExportFidelityReport = (
  diagnostics: Readonly<
    Record<Exclude<DiagnosticKind, "unsupported">, readonly unknown[]>
  > & {
    readonly unsupported: readonly Pick<DisplayUnsupported, "construct">[];
  },
): PdfExportFidelityReport => {
  const counts = {
    unsupported: diagnostics.unsupported.length,
    layoutGaps: diagnostics.layoutGaps.length,
    unencodable: diagnostics.unencodable.length,
    measurementSubstitutions: diagnostics.measurementSubstitutions.length,
    embeddingSubstitutions: diagnostics.embeddingSubstitutions.length,
  } satisfies PdfExportFidelityReport["counts"];

  let status: PdfExportFidelityReport["status"] = "no-reported-loss";
  for (const key of Object.keys(SEVERITY)) {
    if (!isDiagnosticKind(key) || counts[key] === 0) continue;
    // Suppressing hidden text is intentional in print. Keep the raw count
    // for inspection, but do not treat it as lost content.
    if (
      key === "unsupported" &&
      diagnostics.unsupported.every(
        ({ construct }) => construct === UNSUPPORTED_CONSTRUCT.hiddenRun,
      )
    )
      continue;
    status = SEVERITY[key];
    if (status === "degraded") break;
  }
  return { status, counts };
};
