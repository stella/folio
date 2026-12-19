---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

A caret that names no gap at the edge of a content control, link or bidi wrapper stands outside it, also when the container opens with a rendered page break or an empty wrapper, as it does without them. A paragraph break, a tab and typed text there all go before the control and keep it whole, direct or suggested. Operations and editor intents resolve every unnamed gap through one owner.
