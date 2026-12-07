---
"@stll/folio-core": patch
---

A justified first line with a visible list marker now measures its overflow against the room left after the marker, the same budget the line breaker uses, so a line kept by shrinking its spaces paints contracted inside the right margin instead of at natural width past it.
