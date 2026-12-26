---
"@stll/folio-core": patch
---

Release the hidden editor's view, its plugin views and its room in full when a host callback or a plugin throws while the view opens or closes, then pass the first error on. When one throws while the view takes on a document, the next sync completes the view's plugin views and its room. A sync from a callback or plugin during that time opens no second view or room, and a close takes effect once the view has opened.
