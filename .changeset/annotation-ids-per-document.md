---
"@stll/folio-core": minor
---

Ids that a template plan, a bilingual document or a renumbered bookmark adds now come from the document's own annotation ids. Revisions, comments, bookmarks and the other annotations share one id space across every part, so a new id never repeats one of them.

Breaking: the server `bookmark` builder needs an `id`. Use `createAnnotationIds(doc)` to get ids that the document does not already hold. Bookmark ids no longer come from a process-wide counter.
