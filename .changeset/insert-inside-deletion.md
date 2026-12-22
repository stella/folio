---
"@stll/docx-core": minor
---

`insertText` inside tracked-removed content that no other run borders now inserts what an `insertContent` of one closed run with the same formatting inserts: the text cuts the removed record and stands between its pieces, as a tracked insertion or as plain text. Undoing it joins the pieces again.

Breaking: `insertText` no longer refuses there with `insideTrackedDeletion`.
