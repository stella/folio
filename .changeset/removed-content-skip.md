---
"@stll/folio-core": minor
"@stll/folio-agents": patch
---

The skip reason for an operation whose content an earlier operation of the same batch took away is now `removedContent`, with `message` naming that operation.

Breaking: `FolioAIEditSkipReason` no longer has `overlappingOperation`; code that matches it matches `removedContent`.
