---
"@stll/folio-vue": patch
"@stll/folio-react": patch
---

Buttons in the Vue editor's dialogs (Insert Symbol, Insert Table, Find and Replace, Image Properties, Hyperlink), the text context menu, the table style gallery, the print button, the table insert (+) button and the floating Add comment button now act on click, so Enter, Space and assistive technology activate them as a pointer does. They still keep the editor's selection on a pointer press. Toolbar edit buttons act on click for every kind of press. In the Insert Table, Split Cell, Set Numbering Value, Page Setup and Table Properties dialogs, Enter on a button (Cancel, a table style) now activates that button instead of submitting the dialog; Enter in a field still submits. In React, the table insert (+) button and the floating Add comment button act on click too.
