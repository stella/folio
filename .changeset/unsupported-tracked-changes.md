---
"@stll/docx-core": patch
"@stll/folio-core": minor
"@stll/folio-agents": minor
"@stll/folio-cli": patch
---

List the tracked changes of the body and the styles that folio keeps but cannot resolve, such as one inside an equation or in a style.

Breaking: in `@stll/folio-core` and `@stll/folio-agents`, `getChanges` can return a change of type `unsupported`, which `FOLIO_REVIEW_CHANGE_KINDS` does not include, and every change has a required `part`. In `@stll/folio-core`, every entry of `skipped` also has a required `part`, and its `reason` can be `unsupported` as well as `contentControlLock`. Code that switches over a change's type or a skip's reason needs a case for `unsupported`; code that builds these values needs a `part`.

- `getChanges` returned nothing for these changes; it now returns each with type `unsupported` and the `element` that records it. The `part` names the story or the styles a change stands in.
- `acceptAll` and `rejectAll` reported `skipped: []` with such a change left in the document; `skipped` now holds each one with its `part`, the reason `unsupported` and its `element`.
- `folio accept --all` and `folio reject --all` reported `remaining: 0`; `remaining` now counts them, and `skipped` says why each was left.
- A list-number field keeps the tracked change of its number when its paragraph is saved again.
- A changed table grid is resolved with every other change by `acceptAll` and `rejectAll`.

Reading a document with its changes accepted or rejected works when such changes are left in it: `readReviewedStory` lists them in `changes` for every view.
