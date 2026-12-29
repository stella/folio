---
"@stll/folio-core": patch
---

Keep editor-only paragraph bindings local when sending room history. This lets collaborators follow Undo and Redo for whole paragraph replacements and joins of list items with explicit indents. Undo after joining numbered items with inherited indents can stop the writer’s room connection. Other collaborators still see the join.
