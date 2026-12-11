---
"@stll/folio-core": patch
"@stll/folio-fonts": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Shape variable OpenType faces at their requested `wght` axis coordinate, delegate AAT-only (`morx`/`kerx`/`trak` without `GSUB`/`GPOS`) faces to browser measurement when available, isolate failed font faces so another weight of the same family is never substituted, order glyph fallback stacks by run script, and bundle Caladea 1.002 (`crosextrafonts-20130214`, Apache-2.0) for 1.172 em line height and tabular digits.
