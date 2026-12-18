/**
 * The contract every extended corpus invariant implements.
 *
 * The first four invariants the gate shipped with all run off one parse. So do
 * these, and for the same reason: a 4.5 MB package takes tens of seconds to
 * parse, so an invariant that re-parsed the input would cost more than it
 * proves. Each one receives the already-parsed model and the original bytes,
 * and returns failures plus the wall time of every stage it ran.
 *
 * Budgets are advisory, not preemptive. Nothing here can interrupt a
 * synchronous serializer mid-call, so a stage that overruns is recorded as a
 * failure after the fact and the file's remaining stages are skipped; the
 * worker deadline in `corpus-pool.ts` remains the only hard stop. Recording the
 * overrun is the point: a stage that needs a minute on one package is a
 * performance cliff, which is a finding of its own.
 */

import type { HeadlessFontSource } from "@stll/folio-core/fonts/headlessMeasure";
import type { Document } from "@stll/folio-core/types/document";

import type { CorpusFailure, CorpusInvariant } from "../corpus-signature";

export const EXTENDED_CORPUS_INVARIANTS = {
  reserialize: "reserialize",
  editorRoundTrip: "editor-round-trip",
  editorProjection: "editor-projection",
  editLocality: "edit-locality",
  opInverse: "op-inverse",
  opLocality: "op-locality",
  saveIdempotence: "save-idempotence",
  schemaValidity: "schema-validity",
  pipelineTotality: "pipeline-totality",
  pdfExport: "pdf-export",
  kernelDifferential: "kernel-differential",
  trackedStructure: "tracked-structure",
  performance: "performance",
} as const;

export type ExtendedCorpusInvariant =
  (typeof EXTENDED_CORPUS_INVARIANTS)[keyof typeof EXTENDED_CORPUS_INVARIANTS];

/**
 * Which baseline file owns a signature.
 *
 * One family per file, so that a change to one invariant's findings never
 * rewrites another's, and a branch that adds an invariant never conflicts with
 * a branch that re-measures an existing one.
 */
export const CORPUS_INVARIANT_FAMILIES = {
  /** The gate's original four plus `completes`, which keep `corpus/baseline.json`. */
  core: "core",
  reserialize: "reserialize",
  editorRoundTrip: "editor-round-trip",
  editorProjection: "editor-projection",
  editLocality: "edit-locality",
  opInverse: "op-inverse",
  opLocality: "op-locality",
  saveIdempotence: "save-idempotence",
  schemaValidity: "schema-validity",
  pipelineTotality: "pipeline-totality",
  pdfExport: "pdf-export",
  kernelDifferential: "kernel-differential",
  trackedStructure: "tracked-structure",
  performance: "performance",
} as const;

export type CorpusInvariantFamily =
  (typeof CORPUS_INVARIANT_FAMILIES)[keyof typeof CORPUS_INVARIANT_FAMILIES];

/**
 * Whether a family's findings ratchet, require zero findings, or only report.
 *
 * The ratchet is exact in both directions: a signature that gains files is a
 * regression, and one that loses them must be written down before the gate
 * passes again. That rule needs a verdict that depends on the input alone. A
 * wall-clock verdict does not: the same file on a loaded machine crosses a
 * budget it clears on an idle one, so a baseline measured under load fails a
 * quiet run and a baseline measured idle fails a busy one. Recording timings
 * and ratcheting them are different jobs, and only the first is sound here.
 *
 * The operation families require zero findings. Their threshold is code-owned,
 * never a writable baseline; observed failures survive report-only file entries.
 * So does `pdf-export`: content the export drops without reporting it is never
 * an accepted state, so there is no count of it to ratchet.
 *
 * A report-only family is measured, written to the census and printed in the
 * report with its outliers. It owns no baseline file and is never compared.
 * Deterministic performance guards are separate work.
 *
 * `editor-projection` is report-only for a different and temporary reason: a
 * family's first baseline has to be measured over the whole tier-1 corpus, and
 * only the nightly runs that. Writing one from a scoped run would record counts
 * that are low because of the selection, which the next full run reads as a
 * regression. It flips to `gating` in the pull request that commits the first
 * nightly-measured `corpus/baselines/editor-projection.json`; until then its
 * findings are in the census and in the report and in no baseline.
 */
export const CORPUS_FAMILY_GATING = {
  [CORPUS_INVARIANT_FAMILIES.core]: "gating",
  [CORPUS_INVARIANT_FAMILIES.reserialize]: "gating",
  [CORPUS_INVARIANT_FAMILIES.editorRoundTrip]: "gating",
  [CORPUS_INVARIANT_FAMILIES.editorProjection]: "report-only",
  [CORPUS_INVARIANT_FAMILIES.editLocality]: "gating",
  [CORPUS_INVARIANT_FAMILIES.opInverse]: "zero",
  [CORPUS_INVARIANT_FAMILIES.opLocality]: "zero",
  [CORPUS_INVARIANT_FAMILIES.saveIdempotence]: "gating",
  [CORPUS_INVARIANT_FAMILIES.schemaValidity]: "gating",
  [CORPUS_INVARIANT_FAMILIES.pipelineTotality]: "gating",
  [CORPUS_INVARIANT_FAMILIES.pdfExport]: "zero",
  [CORPUS_INVARIANT_FAMILIES.kernelDifferential]: "gating",
  // Report-only until its first nightly-measured baseline, as editor-projection.
  [CORPUS_INVARIANT_FAMILIES.trackedStructure]: "report-only",
  [CORPUS_INVARIANT_FAMILIES.performance]: "report-only",
} as const satisfies Record<
  CorpusInvariantFamily,
  "gating" | "zero" | "report-only"
>;

export type CorpusFamilyGating =
  (typeof CORPUS_FAMILY_GATING)[CorpusInvariantFamily];

export const isGatingFamily = (family: CorpusInvariantFamily): boolean =>
  CORPUS_FAMILY_GATING[family] !== "report-only";

/** These families allow no findings and cannot acquire a baseline allowance. */
export const isZeroFamily = (family: CorpusInvariantFamily): boolean =>
  CORPUS_FAMILY_GATING[family] === "zero";

export const EXTENDED_INVARIANT_FAMILY = {
  [EXTENDED_CORPUS_INVARIANTS.reserialize]:
    CORPUS_INVARIANT_FAMILIES.reserialize,
  [EXTENDED_CORPUS_INVARIANTS.editorRoundTrip]:
    CORPUS_INVARIANT_FAMILIES.editorRoundTrip,
  [EXTENDED_CORPUS_INVARIANTS.editorProjection]:
    CORPUS_INVARIANT_FAMILIES.editorProjection,
  [EXTENDED_CORPUS_INVARIANTS.editLocality]:
    CORPUS_INVARIANT_FAMILIES.editLocality,
  [EXTENDED_CORPUS_INVARIANTS.opInverse]: CORPUS_INVARIANT_FAMILIES.opInverse,
  [EXTENDED_CORPUS_INVARIANTS.opLocality]: CORPUS_INVARIANT_FAMILIES.opLocality,
  [EXTENDED_CORPUS_INVARIANTS.saveIdempotence]:
    CORPUS_INVARIANT_FAMILIES.saveIdempotence,
  [EXTENDED_CORPUS_INVARIANTS.schemaValidity]:
    CORPUS_INVARIANT_FAMILIES.schemaValidity,
  [EXTENDED_CORPUS_INVARIANTS.pipelineTotality]:
    CORPUS_INVARIANT_FAMILIES.pipelineTotality,
  [EXTENDED_CORPUS_INVARIANTS.pdfExport]: CORPUS_INVARIANT_FAMILIES.pdfExport,
  [EXTENDED_CORPUS_INVARIANTS.kernelDifferential]:
    CORPUS_INVARIANT_FAMILIES.kernelDifferential,
  [EXTENDED_CORPUS_INVARIANTS.trackedStructure]:
    CORPUS_INVARIANT_FAMILIES.trackedStructure,
  [EXTENDED_CORPUS_INVARIANTS.performance]:
    CORPUS_INVARIANT_FAMILIES.performance,
} as const satisfies Record<ExtendedCorpusInvariant, CorpusInvariantFamily>;

/**
 * Which baseline file owns a signature. It lives beside the map it reads so
 * that both censuses can classify a failure without importing each other.
 */
export const familyOf = (invariant: CorpusInvariant): CorpusInvariantFamily =>
  // SAFETY: the map is total over the extended invariants; anything else is a
  // core invariant, which keeps `corpus/baseline.json`.
  EXTENDED_INVARIANT_FAMILY[invariant as ExtendedCorpusInvariant] ??
  CORPUS_INVARIANT_FAMILIES.core;

export const isGatingFailure = ({
  invariant,
}: {
  invariant: CorpusInvariant;
}): boolean => isGatingFamily(familyOf(invariant));

export const isZeroFailure = ({
  invariant,
}: {
  invariant: CorpusInvariant;
}): boolean => isZeroFamily(familyOf(invariant));

/** Milliseconds a single invariant may take on one file before the overrun is a finding. */
export const DEFAULT_INVARIANT_BUDGET_MS = 30_000;

export type CorpusInvariantInput = {
  /** The file as read, for the invariants that need the package rather than the model. */
  bytes: Uint8Array;
  /** The same bytes as a standalone buffer, which the save entry points require. */
  buffer: ArrayBuffer;
  parsed: Document;
  /** The main part as the package relationship names it. */
  documentPart: string;
  budgetMs: number;
};

/**
 * No face binaries at all, for the invariants that lay out.
 *
 * The provider measures every face with its documented stand-in, which lays out
 * pages nobody should trust and is exactly right here: these invariants ask
 * whether the engines run and what they drop, not where the lines break.
 * Shipping a font set would make a verdict depend on which fonts the machine
 * had.
 */
export const NO_FONTS = {
  load: () => [],
} as const satisfies HeadlessFontSource;

/**
 * An instant, rather than the clock, everywhere a stage stamps one.
 *
 * A PDF's creation date and a tracked change's timestamp both reach the output
 * bytes. Reading them from the clock would make a stage's result differ between
 * two runs over one package, which is the opposite of what a gate wants.
 */
export const FIXED_TIMESTAMP = "2026-01-01T00:00:00.000Z";

/** Wall time per named stage, in milliseconds, for the performance census. */
export type StageTimings = Record<string, number>;

export type CorpusEvaluatedOutcome = {
  status: "evaluated";
  failures: CorpusFailure[];
  timings: StageTimings;
};

export const DECLARED_REFUSAL_REASONS = {
  SIGNED_PACKAGE: "signed-package",
} as const;
export type DeclaredRefusalReason =
  (typeof DECLARED_REFUSAL_REASONS)[keyof typeof DECLARED_REFUSAL_REASONS];

/** Only operation invariants can decline signature-invalidating normalization. */
export const DECLARED_REFUSAL_INVARIANTS = {
  opInverse: EXTENDED_CORPUS_INVARIANTS.opInverse,
  opLocality: EXTENDED_CORPUS_INVARIANTS.opLocality,
} as const;
export type DeclaredRefusalInvariant =
  (typeof DECLARED_REFUSAL_INVARIANTS)[keyof typeof DECLARED_REFUSAL_INVARIANTS];
export type CorpusDeclaredRefusal = {
  invariant: DeclaredRefusalInvariant;
  reason: DeclaredRefusalReason;
};
export type CorpusInvariantOutcome =
  | CorpusEvaluatedOutcome
  | {
      status: "declared-refusal";
      refusal: CorpusDeclaredRefusal;
      timings: StageTimings;
    }
  | {
      /**
       * The invariant stopped between two steps once its budget was spent:
       * no verdict. Findings it recorded before the stop still count.
       */
      status: "budget-stopped";
      failures: CorpusFailure[];
      /** What it had checked when it stopped, e.g. `2 of 6 sequences`. */
      checked: string;
      timings: StageTimings;
    };

/**
 * A budget a long invariant reads between its own steps. Budgets stay
 * advisory inside a step; between steps an invariant that has spent its
 * budget stops, so one slow package cannot starve the file's other
 * invariants.
 */
export type InvariantBudgetClock = { spent: () => boolean };

export const invariantBudgetClock = (
  budgetMs: number,
): InvariantBudgetClock => {
  const started = Bun.nanoseconds();
  return { spent: () => (Bun.nanoseconds() - started) / 1e6 > budgetMs };
};

export type CorpusInvariantModule = {
  invariant: ExtendedCorpusInvariant;
  run: (input: CorpusInvariantInput) => Promise<CorpusInvariantOutcome>;
};

/**
 * Run one stage, recording its wall time whether it answers or throws.
 *
 * `run` may be synchronous: several stages are, and forcing them through an
 * `async` wrapper only to satisfy this signature would put a lint suppression
 * in every invariant.
 */
export const timeStage = async <T>(
  timings: StageTimings,
  stage: string,
  run: () => T | Promise<T>,
): Promise<T> => {
  const started = Bun.nanoseconds();
  try {
    return await run();
  } finally {
    timings[stage] = (Bun.nanoseconds() - started) / 1e6;
  }
};

export const totalStageMs = (timings: StageTimings): number =>
  Object.values(timings).reduce((total, ms) => total + ms, 0);
