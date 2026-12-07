---
"@stll/folio-core": patch
---

A paragraph style that removes its base style's numbering (`w:numId w:val="0"`) no longer inherits the base's leading and first-line indents, which only positioned the removed list marker. The style's own `w:ind` and the base's trailing indent still apply.
