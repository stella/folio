---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

A comment range that holds only pending insertions keeps its comment when they are rejected after reopening: a load reads such a range as a point, as it reads an empty one. A point comment whose range gains words and later loses them all retires as a range comment does, so its fate is the same whether or not the document was reopened in between. A range marker inside a pending change counts where resolving that change leaves it. `loadedAnchorKinds` gives the anchor kind a load reads for each root comment.
