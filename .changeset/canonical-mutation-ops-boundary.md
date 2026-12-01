---
"@stll/folio-core": patch
---

Split `CanonicalMutationOps` out of `CanonicalSession` open/projection (`canonicalSessionCore`) so browser hosts can defer the ~680 kB document-operations mutation engine until first interaction.
