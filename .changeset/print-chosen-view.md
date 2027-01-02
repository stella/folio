---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
---

Print a document in another view of its tracked changes than the one on screen. `preparePrint({ view, comments })` on the editor ref lays the document out in that view and makes the print ready while the editor stays as it is; its result prints from the reader's press and says whether the browser opened the print. `getReviewState()` names the view on screen and whether any part of the document holds tracked changes or comments. A print now also has the character shading of lines with an exact height on pages not shown yet, and no longer paints selected table cells as selected.
