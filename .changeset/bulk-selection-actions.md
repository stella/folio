---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Speed up whole-document formatting, deletion, and paste on large selections by keeping id pools at the batch level, coalescing paragraph formatting intents, and removing interior paragraphs in one block operation.
