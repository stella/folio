---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Improve ECMA-376 tracked content-control handling and list toggle ergonomics:

- Allow tracked paragraph breaks replacing a whole inline prompt content control (`w:showingPlcHdr`), and fit restored emptied-control slices to the surviving container boundaries.
- Preserve nested removal-locked content controls (`sdtLocked` / `sdtContentLocked`) and crossing bookmark/comment boundaries when emptying a parent `w:sdt`.
- Rewrite plain-paragraph margin/marker `w:ind` when toggling a list on so explicit `left=0`/`firstLine=0` does not override the list level while preserving intentional user indents, continue nearby lists across empty plain separator paragraphs, and clear the `List Paragraph` style when toggling a list off.
