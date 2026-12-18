---
"@stll/folio-core": patch
"@stll/folio-react": patch
---

Image class names live in one registry, `layout-painter/imageClassNames.ts`, which every painter, adapter and test reads, and a lint rule rejects spelled copies of them. The React editor finds a clicked image with the shared `findImageElement`, so it selects pictures floating in table cells as the Vue editor does, and both editors select standalone image fragments.
