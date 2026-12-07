---
"@stll/folio-core": patch
---

On a page that continues a table, a row that cannot split (`w:cantSplit`, or an exact `w:trHeight`) and that the page holds only without the repeated header rows now follows the document's compatibility mode. From mode 15 the repeat is left out and the row starts the page. Earlier modes keep the repeat, and a `w:cantSplit` row stays whole below it instead of splitting.
