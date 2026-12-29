---
"@stll/folio-core": minor
---

A Yjs room containing only an earlier ProseMirror document refuses to open with `legacyProseMirrorRoom` before any write. When both documents are present, `onNotice` reports `olderTextPresent`. Read the earlier text from `doc.getXmlFragment("prosemirror")`. Only this standard fragment is detected. If it arrives later, `openCanonicalYjsRoom` can detect it on sync or a write attempt; `serveCanonicalYjsRoom` checks only when it starts.
