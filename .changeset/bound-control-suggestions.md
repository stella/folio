---
"@stll/folio-core": patch
---

A suggested change in a content control bound to a document property is an edit of that property once it is accepted. Until then the property and the other controls bound to it keep their value, and rejecting the suggestion leaves them as they are. When accepting one replaces a value typed in another control on the same property, the save reports `boundControlReplaced`.
