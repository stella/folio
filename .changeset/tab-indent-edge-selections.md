---
"@stll/folio-core": patch
---

Tab at the very start of a paragraph outside a list now sets a first-line indent (`w:ind/@w:firstLine`) and keeps the text; a second Tab steps the left indent, and Shift+Tab or Backspace takes the indent back. A selection that runs from a plain paragraph into a list paragraph now changes the list level on every input path, as one that starts in the list does, and a paragraph numbered by its style takes Tab as a list paragraph there too.
