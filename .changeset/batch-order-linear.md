---
"@stll/docx-core": patch
---

Order a batch with one access read per operation, and read a story for comment anchors and range ends only when a deleted paragraph holds one, so deleting many paragraphs no longer slows with the cube of their count.
