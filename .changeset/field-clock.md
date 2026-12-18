---
"@stll/folio-core": minor
"@stll/folio-cli": patch
---

`DATE` and `TIME` fields read an explicit clock (instant, time zone and locale) instead of the process's. PDF export takes it from its options, so the same document and options give the same bytes on any machine:

- `exportDocxToPdf` gains `timeZone` (an IANA zone, default `"UTC"`) and `locale` (a BCP 47 tag, default `"en-US"`), read with `timestamp`.
- `buildDocxDisplayList` takes a required `clock`; `layoutHeadlessDisplayList` takes a required `clock`; `layoutDocxHeadless` takes an optional `clock` (default: the Unix epoch in UTC, `en-US`). The editor reads its environment's clock once per layout run.
- `formatDate(date, format)` is now `formatDate(clock, format)`. `FieldContext.now` and `SharedFieldInputs.now` are replaced by `clock: FieldClock`.
- Every field is evaluated once, when its story is measured, and each measured line carries the text of its fields (`MeasuredLine.fieldText`). The PDF display list and the editor's page painter both paint from it, so every field draws exactly the text it was measured at; the painters no longer evaluate fields themselves. A body or note field is `fixed`, evaluated for the page its line lands on (in a table row split over pages, the page that paints its line; a line an exact-height row clips away takes the row's first page); a page number or page formula in a repeated table header row is `perPage`, so each copy paints its own page; a header or footer page number, page formula or `STYLEREF` is `perPage`, measured at the widest value any page shows and painted with its own page's.
- `FieldTextValues` maps a field run's `pmStart` to a `MeasuredFieldText` (`{ type: "fixed", text }` or `{ type: "perPage", measureText }`) instead of a string. `measureParagraph` requires it as `options.fieldValues`; pass `NO_FIELD_VALUES` before fields are evaluated, and `measuredFieldValues(block, measure)` to re-measure a paragraph with the values it was measured at. `measureParagraphs` is removed.
- `resolveFieldValues(blocks, pages, shared)` is now `resolveFieldValues({ blocks, measures, pages, shared })`; `measures` are the ones `pages` were laid out from, and place each field by its line.
- `buildHeaderFooterFieldValues` is now `buildStoryFieldValues`, and `HeaderFooterFieldInputs` is now `StoryFieldInputs`. Note fields are resolved by `resolveNoteFieldValues(blocks, note, inputs)`.
- Header, footer and note conversion take a `resolveFields` option (a note's also receives which note it measures); their `measureBlocks` (`MeasureBlocksFn`) receives each field's text as a third argument. `RenderContext` and `RenderPageOptions` no longer take bookmark or `SEQ` inputs.
- A page's field context (`PageFieldContext`: page number and format, page counts, running style) comes only from `layoutPageFieldContext({ page, totalPages, sectionPageCounts, runningStyleReferences })` (exported from `@stll/folio-core/layout-painter`, with `PageFieldContext` and `RunningStyleReferences`); `RenderContext` extends it and takes its `pageNumber`, `pageNumberFormat`, `totalPages`, `sectionPages` and `runningStyle` from it, so a hand-built page number no longer type-checks. `renderFootnoteArea` requires its `context`.
- A field with no evaluated value is measured and painted at its cached result, an empty one included.
- `layoutDocxHeadless` lays the body out again while its fields' values, its notes' fields or its header and footer heights change (at most three layouts), as the editor does. A layout that has not settled by then is reported in `unsupported` as an `unsettledFields` gap; `HeadlessLayoutGap` is a union discriminated by `kind`. A field in a split table row whose line no part of the row paints is reported as an `unplacedField` gap, and `resolveFieldValues` returns it in `unplaced`.
- `SECTIONPAGES` paints the page count of its own section in PDF export.
- Date content controls write their body from the picked calendar date and time in every time zone.
- `folio render` reads fields at `--date` in UTC, and refuses a date it cannot read; `folio serve` at the time of each render.
