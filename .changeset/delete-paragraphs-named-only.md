---
"@stll/docx-core": minor
---

Remove the `joinedWords` option of the `deleteParagraphs` editor intent: a deletion removes only the paragraphs it names. A tracked deletion of one's own inserted break before an inserted table is now recorded beside that insertion even when a pending join runs into it, so accepting runs the joined words into the table as the direct deletion does.
