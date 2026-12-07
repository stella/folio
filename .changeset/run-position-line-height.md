---
"@stll/folio-core": patch
---

A line holding text that `w:position` raises or lowers now grows to fit it, as a line holding a raised picture already did: raised text adds room above the baseline and lowered text below it, unless the line's other text already clears it. An `atLeast` line height that holds the shifted text keeps its height, and an exact line height stays fixed. Footnote and endnote text whose reference mark is raised this way now keeps its line spacing, so note areas reserve the same room on the page.
