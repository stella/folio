---
"@stll/folio-core": minor
"@stll/folio-cli": patch
---

`DATE` and `TIME` fields read an explicit clock (instant, time zone and locale) instead of the process's. PDF export takes it from its options, so the same document and options give the same bytes on any machine:

- `exportDocxToPdf` gains `timeZone` (an IANA zone, default `"UTC"`) and `locale` (a BCP 47 tag, default `"en-US"`), read with `timestamp`.
- `buildDocxDisplayList` takes a required `clock`; `layoutDocxHeadless` takes an optional `clock` (default: the Unix epoch in UTC, `en-US`).
- `renderPages` and `RenderContext` take a required `fieldClock`. The editor reads its environment's clock once per layout run.
- A header or footer story carries its fields as measured (`HeaderFooterContent.fieldValues`, from the new `resolveFields` conversion option; `measureBlocks` receives their text). PDF export paints each field that is not a page number, page formula or running style reference at exactly that text, so a `DATE` or `TIME` field in a header shows its evaluated value.
- Date content controls write their body from the picked calendar date and time in every time zone.
- `folio render` reads fields at `--date` in UTC; `folio serve` at the time of each render.
