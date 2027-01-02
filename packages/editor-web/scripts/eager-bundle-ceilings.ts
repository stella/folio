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
// Main at 30a18108d21e measured React 4,140,246 / 1,330,319 / 938,980 and
// Vue 4,033,691 / 1,293,145 / 939,089 bytes (minified / gzip / ops).

import type { EagerAdapter, EagerMetrics } from "./eager-growth";

export const EAGER_BUNDLE_CEILINGS = {
  react: { minified: 4_205_000, gzip: 1_355_000, docxOps: 1_003_000 },
  vue: { minified: 4_098_000, gzip: 1_318_000, docxOps: 1_004_000 },
} as const satisfies Record<EagerAdapter, EagerMetrics>;
