---
"@stll/docx-core": patch
"@stll/folio-core": minor
"@stll/folio-agents": minor
"@stll/folio-cli": minor
---

`getChanges` lists the tracked changes of every part: the body, each header and footer, each footnote and endnote, and the styles. Each change names its part, and a change folio keeps but cannot resolve is in the same list with type `unsupported`.

- `acceptChange` and `rejectChange` decide a change in the part it stands in. Pass the change from `getChanges()` to name its part. A bare id held by changes in more than one part is refused with `FolioChangeIdInSeveralPartsError`, which lists those parts.
- `folio accept` and `folio reject` answer such an id with the `ambiguousTarget` error, which names the parts in its details. `remaining` counts every change the document still states.
- A custom XML range start that records a change is listed with the package's other changes.

Breaking: in `@stll/folio-core`, code that matched a change from `getChanges` by its id alone can now meet the same id in another part; compare the `part` as well.
