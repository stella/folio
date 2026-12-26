---
"@stll/folio-core": minor
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Dragging a table's column, row or edge border ends at the pointer at every zoom level, and a border held at its smallest size waits there until the pointer returns to it. In Vue, a column border in a right-to-left table now moves the right way.

`@stll/folio-core/prosemirror/tableResize` no longer exports `TWIPS_PER_PIXEL` and `clampRowResizeDelta`. Convert with `screenPixelsToTwips`, which takes the zoom, or with `pixelsToTwips` and `twipsToPixels` from `@stll/folio-core/utils/units`; `extentDragStep` holds a row or an edge column at its minimum.
