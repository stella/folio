---
"@stll/folio-core": patch
---

A run format picked with the caret strictly inside a word, such as bold, italic or a font, now formats the whole word as one undoable change, from the formatting at the caret, and the caret stays where it was. At a word's edge it still applies to the text typed next, and a highlight stays a pen for the next typed text. A word is letters, digits, combining marks and apostrophes; a space, a hyphen, punctuation, an inline object or tracked deleted text ends it.
