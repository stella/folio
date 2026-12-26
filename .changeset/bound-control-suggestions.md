---
"@stll/folio-core": patch
---

A suggested change in a content control bound to a document property, a paragraph break included, is an edit of that property once it is accepted. Until then, the property and the other controls bound to it keep their value. Rejecting the suggestion leaves them as they are, or, where the file arrived with the suggested value already in the property, restores the earlier value, also when the control is then removed. When accepting a suggestion replaces another value typed in a control on the same property, the save reports `boundControlReplaced`.
