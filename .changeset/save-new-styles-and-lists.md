---
"@stll/folio-core": patch
---

Save the definition of a new list where the numbering part of the file is empty or has no definitions yet, and of a new style where the file has no main document part. Both were left out, so the paragraphs opened without them. A list that cannot be written into the part it belongs in now fails the save with `DocxPackageFidelityError`, as a style does.
