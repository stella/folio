---
"@stll/folio-core": patch
"@stll/docx-core": patch
---

A document that sets `w:doNotUseHTMLParagraphAutoSpacing` now keeps each paragraph's stated `w:before` and `w:after` where `w:beforeAutospacing` or `w:afterAutospacing` is set, in the body, tables, headers, footers and notes, instead of replacing them with automatic spacing. The setting is read into `DocumentSettings.doNotUseHTMLParagraphAutoSpacing`.
