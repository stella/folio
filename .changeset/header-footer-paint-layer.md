---
"@stll/folio-core": patch
---

Header and footer content now paints as one layer under the main document in rendered PDF and display-list output: a header or footer picture set in front of text covers only the header or footer text, and body text, shading and pictures paint over it. Behind-text pictures in a header or footer now paint at the bottom of that layer instead of being left out.
