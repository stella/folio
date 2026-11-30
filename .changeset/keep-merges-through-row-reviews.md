---
"@stll/docx-core": patch
---

Rejecting an inserted table row gives back the rows the document had: a vertical merge the inserted row lay in joins again, and none of the inserted row's content moves into a row that stays. Accepting a recorded cell merge (`w:cellMerge`) applies the vertical merge it records to a cell that states none.
