---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

A block put before or after a last paragraph that is deleted as a tracked change stays a paragraph of its own once the changes are accepted, and deleting that paragraph again changes nothing. The same holds for a block moved there, and beside a content control the block stays outside the control.

Four results at that place differ from earlier versions:

- A second block inserted directly, in a later call and without properties of its own, takes those of the block inserted before it.
- After a tracked insertion with other properties than the kept words (a heading, for example), a tracked block put after the new one is refused with `pendingParagraphPropertyChange`; put before the deleted paragraph, it is applied.
- Where the paragraph's properties were changed after its deletion, a block put before it is refused with `pendingParagraphPropertyChange`, since the kept words show that change.
- After a paragraph with words whose deleted last neighbour recorded a property change (a deleted heading, for example), a tracked block is applied; earlier versions refused it with `pendingParagraphPropertyChange`. Rejecting only that block leaves the deleted paragraph's mark, empty.
