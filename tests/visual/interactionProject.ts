/** The files Playwright's `interactions` project runs; CI selects from the same set. */
export const INTERACTION_SPEC_MATCH =
  /(?:interactions|editing-flows)\.spec\.ts/u;

/** The fuzzers run in projects of their own. */
export const INTERACTION_SPEC_IGNORE =
  /(?:(?:canonical-)?browser-input|ai-human-interleaving)-fuzz\.interactions\.spec\.ts/u;
