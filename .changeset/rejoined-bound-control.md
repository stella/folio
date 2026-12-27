---
"@stll/folio-core": patch
---

A content control bound to a custom XML value and cut in pieces by a suggestion pasted into it is the control it was once every suggestion in it is rejected, or the pasted text is struck out again: it keeps its binding, and the save writes what it shows to the value and to the other controls on it. Cutting it or joining it again is no edit of the value, text typed in a piece counts when it was typed, and a control struck and accepted as a whole leaves the value as it stood. Where a part of it is deleted, the first piece left is the control, and the deletion is an edit from when it was made, counted once the control stands alone or is whole again.

Limit: while it stands in pieces, or once the pasted text is accepted, only one piece keeps the binding and the value can be a part of the text, also of a placeholder prompt. A document opened with the pieces already in it has no record of the cut: joining them then counts as an edit, and the save reports it where it replaces another value.
