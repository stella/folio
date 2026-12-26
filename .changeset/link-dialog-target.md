---
"@stll/folio-core": patch
"@stll/folio-react": patch
---

Keep the link dialog on the link it was opened on, open with its text when the document does not take the link, and accept the addresses a document can hold. `HyperlinkDialog` hosts may return `{ refused }` from `onSubmit` and `onRemove` to say why.
