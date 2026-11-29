---
"@stll/folio-core": patch
"@stll/folio-cli": patch
---

`compareDocx` and `generateRedlineDocx` resolve to both versions of long agreements more often:

- A row the revision adds keeps a comment or a cell-level bookmark end it carries. Such a row was previously skipped and lost on accept.
- Footnotes and endnotes pair by the notes they are rather than by package ids, so a note added before others no longer shifts every later note onto its neighbour.
- A note only the revision has comes into the redline with the inserted reference to it, also from inside an added row.
- A section break that moves to a neighbouring paragraph, or is added to or removed from a paragraph that keeps its text, is recorded on the paragraphs it ends.
