---
"@stll/folio-core": patch
---

Keep editor-only paragraph bindings local when sending room history. This lets collaborators follow Undo and Redo for whole paragraph replacements and joins of list items with explicit indents. Joins with inherited list indents still have a separate review-field constraint.
