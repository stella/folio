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
// Main at 876504389d05 measured React 3,969,291 / 1,259,302 / 898,535 and
// Vue 3,870,707 / 1,228,920 / 898,643 bytes (minified / gzip / ops).

import type { EagerAdapter, EagerMetrics } from "./eager-growth";

export const EAGER_BUNDLE_CEILINGS = {
  react: { minified: 4_034_000, gzip: 1_284_000, docxOps: 963_000 },
  vue: { minified: 3_935_000, gzip: 1_253_000, docxOps: 963_000 },
} as const satisfies Record<EagerAdapter, EagerMetrics>;
