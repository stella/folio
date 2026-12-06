---
"@stll/folio-fonts": minor
"@stll/folio-core": patch
"@stll/folio-cli": patch
---

Characters a bundled face lacks now measure and paint from a face that has them instead of as `.notdef`. Every family falls back to its generic's stand-in (Lato's cut has no `č`, `ř` or `ő`; Arimo has them), then to Noto Sans Symbols 2 (`●`, `■`, `☐`, `✓`) and Noto Sans Math (`≤`, `≠`, `⇒`, `‡`, the narrow no-break space), which `@stll/folio-fonts` now ships with `role: "fallback"` in `FOLIO_FONT_FAMILIES`. The headless measurer, the PDF writer and `fontFaceCss` resolve each code point to the same binary, so `folio render` paints `[●]` in a PDF, PNG or HTML at the width it was laid out with.
