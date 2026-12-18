---
"@stll/folio-core": patch
---

- `selectForPage` (`display-list/build/furniture`) is exported: the header, footer and watermark the display list paints on a page.
- A header or footer's positioned text box and anchored picture name their story on their own hit region, so paint behind the story's text resolves to its story without model positions.
- `footnoteBlockExtents` and `footnoteWindowShows` (`layout-engine/footnoteContinuation`) are exported: where a note's lines, rows and blocks end, and whether a page's window of the note shows one.
- `fieldContextForPage` (`display-list/build/furniture`) is exported: the page number, page count and running headings every field on a page reads.
- `DisplayUnsupported["construct"]` is the closed `DisplayUnsupportedConstruct` union rather than `string`, and a text box's fill and outline reports name which of the two they are about (`DisplayUnsupportedItem["part"]`).
- An anchored picture in the body paints in its own image hit region, naming its paragraph and run range, as one in a header does.
- `DisplayRotateGroup` carries `regions` over its children, as `DisplayClipGroup` does, so a rotated text box's paragraphs keep their own hit regions.
- A footnote block painted with a measure of another kind is reported as `measureMismatch`, naming its story and block.
- `buildEveryPage` returns the builder with every page built; `DisplayListBuilder["imageOf"]` and `layoutHeadlessDisplayList`'s `imageOf` give the image table entry a picture source was painted from.
