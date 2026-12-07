---
"@stll/folio-core": patch
---

An embedded bold slot whose face is a regular one (by its `OS/2` weight class and bold bits) now registers as regular, so bold runs are emboldened from it instead of painting regular. Exports draw a bold run of a family that embeds only a regular face from that face.
