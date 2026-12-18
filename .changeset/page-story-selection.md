---
"@stll/folio-core": patch
---

- `selectForPage` (`display-list/build/furniture`) is exported: the header, footer and watermark the display list paints on a page.
- A header or footer's positioned text box and anchored picture name their story on their own hit region, so paint behind the story's text resolves to its story without model positions.
- `footnoteBlockExtents` and `footnoteWindowShows` (`layout-engine/footnoteContinuation`) are exported: where a note's lines, rows and blocks end, and whether a page's window of the note shows one.
