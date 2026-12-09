---
"@stll/docx-core": patch
---

A pending revision decision now passes a concurrent paragraph split or join that touches none of the paragraphs it decides, tracked or not, so it is no longer dropped with an undone tracked split of another paragraph.
