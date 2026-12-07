---
"@stll/folio-core": patch
---

A tab whose next default stop (`w:defaultTabStop`) lies past the end of the line now moves to the next line and advances from that line's start, instead of shrinking to the margin. A header or footer paragraph whose last tab overflows its center and right stops now takes the extra line, so the body above it ends where it should.
