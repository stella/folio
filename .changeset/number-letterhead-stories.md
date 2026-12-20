---
"@stll/folio-core": patch
---

Use conventional numbered header and footer filenames when applying letterhead, preserving existing parts and their relationships.

For freshly generated documents, opt into `ifDocumentHasHeaders: "generated-footer"` to keep default page numbers on the letterhead's first, even and ordinary pages unless the letterhead supplies its own footers. Existing documents still skip by default.
