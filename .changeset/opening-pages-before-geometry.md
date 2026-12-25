---
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Keys that move by line, presses and scrolls right after a document opens act on that document's pages: a first layout still waiting for fonts runs at once, and a finished layout is not repeated under the pointer.
