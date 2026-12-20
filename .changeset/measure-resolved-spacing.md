---
"@stll/folio-core": patch
---

Measure every story from the paragraph spacing its painter shows. Contextual and automatic list spacing are resolved once, by `resolveEffectiveParagraphSpacingTree`, before measuring; the public `layoutDocument` resolves the blocks it is given, and the internal measuring and layout steps take only resolved blocks. A body paragraph's measured height no longer counts space its neighbours suppress, a table's first cell after a same-style paragraph is measured as it is painted in every story, and an endnote area measures each note from the spacing the area resolves across its notes. An incremental measure also re-measures a neighbour whose resolved spacing an edit changed, so documents with contextual spacing now take the incremental path. `applyContextualSpacing` is removed from the `layout-engine` entry.
