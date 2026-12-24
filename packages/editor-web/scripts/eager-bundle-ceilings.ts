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
// Main at 8f2a3e0e865c measured React 4,031,246 / 1,282,932 / 907,890 and
// Vue 3,934,216 / 1,252,732 / 907,998 bytes (minified / gzip / ops).

import type { EagerAdapter, EagerMetrics } from "./eager-growth";

export const EAGER_BUNDLE_CEILINGS = {
  react: { minified: 4_096_000, gzip: 1_307_000, docxOps: 972_000 },
  vue: { minified: 3_999_000, gzip: 1_277_000, docxOps: 972_000 },
} as const satisfies Record<EagerAdapter, EagerMetrics>;
