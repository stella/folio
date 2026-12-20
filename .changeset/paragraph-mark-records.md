---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Accept and reject the tracked changes a paragraph mark's formatting change records from before it. Accepting or rejecting everything used to leave them in the document with no change listed; now none is left. Rejecting only the formatting change brings the earlier change back as a pending one. A mark that states two additions or two removals is listed as one change, decided together, and a save keeps every record.
