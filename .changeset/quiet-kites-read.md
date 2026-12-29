---
"@stll/folio-core": minor
---

A Yjs room containing only an earlier ProseMirror document refuses to open with `legacyProseMirrorRoom` before any write. When both documents are present, `onNotice` reports `olderTextPresent`. Read the earlier text from `doc.getXmlFragment("prosemirror")`. Only this standard fragment is detected. If it arrives after opening, detection can wait for sync or a write attempt.
