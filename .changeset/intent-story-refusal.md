---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

The allocator that `createEditorIntentIdAllocator` returns gives a `Result`: an intent addressing a story the document lacks, or a list intent with no paragraph, is refused with `blockNotFound` instead of throwing. A list intent's identities are counted for each of its paragraphs in its own story, so a tracked list spanning the body and a header draws enough of them.
