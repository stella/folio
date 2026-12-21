---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

Attributes in a namespace the canonical table cannot spell are kept with their namespace. A document gives each such namespace one prefix across its parts, in `DocxPackage.foreignNamespaces`. A read and a new document claim it with `claimForeignNamespaces`, and every op admits the namespaces its payload brings before it applies. A save declares each namespace once per part, on the part's root.
