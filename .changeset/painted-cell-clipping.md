---
"@stll/folio-core": minor
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Selection highlights and carets stay inside what a table cell shows: text an exact-height row or a cell's side cuts off gets none, and a cut line gets its shown part. Scrolling to such text stops at the cell's visible edge. The caret of an empty line keeps its height when the page is zoomed. The zoom is read from the page's unrounded height, so a page whose height has a fraction of a pixel is no longer off by up to half a pixel at its foot.

Breaking: `getCoordinatesForPosition` returned a point or null:

- before: `const point = context.getCoordinatesForPosition(pos); if (point) draw(point);`
- now: `const result = context.getCoordinatesForPosition(pos); if (result.type === "shown") draw(result.caret);`

`getCaretPositionFromDom` changes the same way. Both return `{ type: "shown", caret }`, `hidden` with the nearest visible edge, or `notFound`.
