---
"@stll/folio-core": minor
"@stll/folio-agents": minor
"@stll/folio-cli": patch
---

A block's freshness hash covers its content, not only its text: comments, note references, named bookmarks, pictures, fields, links, content controls and pending suggestions. Formatting and how runs are split leave it unchanged. The hash is 128 bits, written as 32 lowercase hexadecimal digits.

Breaking: in `@stll/folio-core` and `@stll/folio-agents`, the precondition field `blockTextHash` is now `blockContentHash`, a snapshot anchor's `textHash` is `contentHash`, a section handle's `headingTextHash` is `headingContentHash`, and a pending suggestion's `originalTextHash` is `originalContentHash`. A hash in the earlier format is refused as invalid; read the block again for its current hash.
