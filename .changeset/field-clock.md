---
"@stll/folio-core": minor
"@stll/folio-cli": patch
---

`DATE` and `TIME` fields read an explicit clock (instant, time zone and locale) instead of the process's. PDF export takes it from its options, so the same document and options give the same bytes on any machine:

- `exportDocxToPdf` gains `timeZone` (an IANA zone, default `"UTC"`) and `locale` (a BCP 47 tag, default `"en-US"`), read with `timestamp`.
- `buildDocxDisplayList` takes a required `clock`; `layoutDocxHeadless` takes an optional `clock` (default: the Unix epoch in UTC, `en-US`). The editor reads its environment's clock once per layout run.
- Every field is evaluated once, when its story is measured, and each measured line carries the text of its fields (`MeasuredLine.fieldText`): `fixed` text, or `perPage` for page numbers and page formulas, which paint their own page's value. The PDF display list and the editor's page painter both paint from it, so a field in the body, a note, a header or a footer draws exactly the text it was measured at; the painters no longer evaluate fields themselves.
- A field with no evaluated value is measured and painted at its cached result, an empty one included.
- `layoutDocxHeadless` lays the body out again while its fields' values change (at most three passes), as the editor does.
- Header, footer and note conversion take a `resolveFields` option; their `measureBlocks` receives each field's text. `RenderContext` and `RenderPageOptions` no longer take bookmark, `SEQ` or clock inputs.
- `SECTIONPAGES` paints the page count of its own section in PDF export.
- Date content controls write their body from the picked calendar date and time in every time zone.
- `folio render` reads fields at `--date` in UTC; `folio serve` at the time of each render.
