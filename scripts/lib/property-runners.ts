/** Harness calls that run generated draws, excluding fixed examples and pinned-only replays. */
export const PROPERTY_RUNNERS: ReadonlySet<string> = new Set([
  "assertProperty",
  "assertKnownProperty",
  "runDetails",
]);
