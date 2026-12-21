---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

A comment list keeps what it holds between its comments that is no comment, such as a range marker or another program's element, in place when its comments are rewritten, by either writer. The parser reads them into `DocumentBody.commentsPreserved`, and `serializeComments` takes them as its required `preserved` option.
