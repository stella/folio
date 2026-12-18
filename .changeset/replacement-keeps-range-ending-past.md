---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

Keep a comment whose range opens among the replaced words and ends past them, such as in the next paragraph, and put the new words in its range; a range opening before the replaced words that keeps nothing else in the author's view, where another author's pending deletion still counts, takes none of them and retires, unless a range opening among them keeps them. Direct and tracked replacements place the new words with one rule: past the ends of the comments the replaced words reached, in the paragraph as the author's own deletions leave it once accepted, so replacements made in turn keep the comments the same edits made directly keep. The new words do not move back into a comment range that held nothing, so rejecting the replacement keeps that comment. A replacement whose start leaves `zeroWidthBefore` out begins past the markers there, for its placement as for its deletion. `gapOutsideExhaustedComments` takes the ranges the text leaves as one `empties` predicate in place of `before` and `taken`.
