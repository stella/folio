---
"@stll/folio-core": minor
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Carets, selections, highlights and decorations stay on their text at every zoom, and while the Vue editor animates a zoom. React's comment cards follow their text through a zoom, including cards placed from the layout while their page is not painted.

Breaking: the functions that place something over the pages measure the scale the pages are painted at, and no longer take a zoom:

- before: `createRenderedDomContext(pages, zoom)`, `new RenderedDomContextImpl(pages, zoom)`, `measureDirectiveGutter(pages, zoom)`, `measureContentLeft(pages, zoom)`, `resolveHeaderFooterSelectionGeometry(pages, selection, zoom)`
- now: `createRenderedDomContext(pages)`, `new RenderedDomContextImpl(pages)`, `measureDirectiveGutter(pages)`, `measureContentLeft(pages)`, `resolveHeaderFooterSelectionGeometry(pages, selection)`

`projectRangesToRects` and the `sync` methods of `BodySelectionOverlay`, `RemoteSelectionOverlay` and `HeaderFooterSelectionOverlay` drop their `zoom` the same way. The scale is read from a painted page and its unrounded layout height, so an element holding no painted page gives no place.
