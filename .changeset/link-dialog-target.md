---
"@stll/docx-core": patch
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Keep the link dialog on the link it was opened on, open with its text when the document does not take the link, and accept the addresses a document can hold. An address that an edit leaves alone stays exactly as the document stores it, an empty tooltip takes the tooltip off, no tooltip keeps the link's own, and an address the document cannot take leaves the link as it was. `HyperlinkDialog` hosts may return `{ refused }` from `onSubmit` and `onRemove` to say why; any other answer closes the dialog.
