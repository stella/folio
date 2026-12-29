---
"@stll/folio-core": minor
---

Opening a Yjs room that holds only an earlier ProseMirror document is refused before anything is written. When both documents are present, the room opens and hosts can offer the earlier text through the new `onNotice` callback. Detection covers the standard `prosemirror` fragment only.
