---
"@stll/folio-react": patch
---

The package keeps its toolbar in a file of its own, so a page that opens a document downloads the toolbar only when it shows one. The formatting shortcuts work before the toolbar arrives, and a toolbar that did not load says so in its place and can be loaded again.
