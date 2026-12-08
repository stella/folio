---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Accepting a deleted paragraph mark that ends a block content control, while the paragraph after the control holds only content pending removal, now waits on that removal: accepting it then takes the paragraph, as accepting both at once does, and rejecting it keeps the paragraph and the break. Accept All also resolves records with nothing to show.
