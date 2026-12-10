---
"@stll/docx-core": patch
---

A removed insertion's seam between two pieces of one later pending deletion waits on that deletion at the depth of its own cut, so rejecting the deletion afterwards joins the pieces around the boundaries the insertion kept.
