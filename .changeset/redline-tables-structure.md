---
"@stll/folio-core": minor
"@stll/folio-cli": patch
"@stll/folio-agents": patch
---

`generateRedlineDocx` runs on the structural comparison `compareDocx` uses, so a redline across a table keeps it a table: added and removed rows are tracked row insertions and deletions in place, a new table arrives as a table, and cell edits stay inside their cells. The result also lists the `changes` and reports `verification`, and `timestamp` sets the revision date. A story that exists on one side only is redlined inside the package, and `unprocessedStories` can now name a story that is not editable or holds unsupported content. `folio compare` reports the redline's `verification`.

A revised paragraph naming a style the revision never defines no longer takes the base's definition of the same id in `compareDocx` either.
