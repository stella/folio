---
"@stll/docx-core": patch
---

Add `paragraphVisibleTextRuns`: each piece of run text a paragraph's accepted view shows, with its run and whether it is content or a content control's placeholder, inline or around the paragraph's block. `locateParagraphInBlockList` also returns the content controls around the paragraph.
