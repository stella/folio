---
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Send the document change notification at least once a second while edits keep coming, in the body, notes and margin drags alike. A notification stays with the document it was made in, and one due during a composition follows once that has settled.
