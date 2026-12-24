---
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Send the document change notification at least once a second while edits keep coming, in the body, notes and margin drags alike. A notification due during a composition follows once that has settled. An edit not yet notified when another document opens is not notified any more; a host that needs it reads the document first.
