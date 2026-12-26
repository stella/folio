---
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Keep the document and its edits when a React editor is hidden and shown again, and report an edit made just before to `onChange` once the editor is shown. In a room, or after a failed load, the editor opens the host's source again. An opened document has one wait for its first layout, also when its view mounts during that wait. A malformed model given to `loadDocument` leaves a running load alone.
