---
"@stll/folio-core": patch
"@stll/folio-agents": patch
---

Text, paragraphs, tables and pictures no longer go into the instruction of a field that opens in one paragraph and reaches its result in a later one, where nothing shows them. An edit at the visible end of the paragraph goes before the field. One with no visible place is refused: a document operation is skipped with the reason `insideFieldInstruction`, naming the first and last paragraph of the field, and the editor shows that the change was not applied.
