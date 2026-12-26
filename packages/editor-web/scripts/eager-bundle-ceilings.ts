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
// Main at 59f30c019303 measured React 4,090,026 / 1,306,019 / 911,265 and
// Vue 3,992,155 / 1,274,973 / 911,373 bytes (minified / gzip / ops).

import type { EagerAdapter, EagerMetrics } from "./eager-growth";

export const EAGER_BUNDLE_CEILINGS = {
  react: { minified: 4_155_000, gzip: 1_331_000, docxOps: 976_000 },
  vue: { minified: 4_057_000, gzip: 1_299_000, docxOps: 976_000 },
} as const satisfies Record<EagerAdapter, EagerMetrics>;
