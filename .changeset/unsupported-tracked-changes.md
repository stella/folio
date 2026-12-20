---
"@stll/docx-core": patch
"@stll/folio-core": patch
"@stll/folio-agents": patch
"@stll/folio-cli": patch
---

List the tracked changes of the body and the styles that folio keeps but cannot resolve, such as one inside an equation or in a style.

- `getChanges` returned nothing for them; it now returns each with type `unsupported` and the `element` that records it. Every change also names the `part` of the document it stands in.
- `acceptAll` and `rejectAll` reported `skipped: []` with such a change left in the document; `skipped` now holds each one with its `part`, the reason `unsupported` and its `element`.
- `folio accept --all` and `folio reject --all` reported `remaining: 0`; `remaining` now counts them, and `skipped` says why each was left.
- A list-number field keeps the tracked change of its number when its paragraph is saved again.
- A changed table grid is resolved with every other change by `acceptAll` and `rejectAll`.

Reading a document with its changes accepted or rejected works when such changes are left in it: `readReviewedStory` lists them in `changes` for every view.
