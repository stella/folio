---
"@stll/folio-core": patch
---

A text box positioned from its paragraph (`wp:positionV relativeFrom="paragraph"`) now reserves its wrap area from the top of the paragraph that holds its anchor, where it paints, so the text it wraps around paginates at the box instead of at an unrelated height. An empty paragraph whose line meets a `wrapTopAndBottom` box moves below it like any other line.
