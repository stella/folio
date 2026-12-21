// Backstop ceilings for the eager editor bundle, in bytes.
//
// A change's own growth is checked against its base (eager-growth.ts): it
// passes within the allowance there, or with a reason file under
// scripts/eager-growth-reasons/. These ceilings only stop slow drift, so a
// feature pull request never edits them. Rule: main as measured plus 64 kB
// minified (docx-core ops included) and 24 kB gzip, rounded up to the next
// kilobyte. Only a release pull request or a dedicated chore pull request
// moves them; the eager check fails a change that edits this file together
// with package source.
//
// Main at 53ae55010e14 measured React 3,910,869 / 1,237,921 / 882,019 and
// Vue 3,809,201 / 1,206,433 / 882,127 bytes (minified / gzip / ops).

import type { EagerAdapter, EagerMetrics } from "./eager-growth";

export const EAGER_BUNDLE_CEILINGS = {
  react: { minified: 3_975_000, gzip: 1_262_000, docxOps: 947_000 },
  vue: { minified: 3_874_000, gzip: 1_231_000, docxOps: 947_000 },
} as const satisfies Record<EagerAdapter, EagerMetrics>;
