/** Source of truth shared by relation execution and oracle mutation coverage. */
export const RELATIONS = [
  "directTracked",
  "rejectAll",
  "saveIdempotent",
  "undo",
  "batchSequential",
  "readerStability",
  "acceptSuggested",
] as const;
export type Relation = (typeof RELATIONS)[number];

/**
 * Relations whose failures are recorded and printed rather than thrown unless
 * FOLIO_SCENARIO_RELATIONS_ENFORCE names them (or is `all`): a new relation
 * reports what it finds in the existing seeds before it gates them.
 */
export const REPORTING_RELATIONS: ReadonlySet<Relation> = new Set([
  "acceptSuggested",
]);
