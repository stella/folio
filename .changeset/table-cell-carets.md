---
"@stll/folio-core": minor
"@stll/folio-react": patch
---

Collaborators' carets show in table cells, nested ones included. Comment cards beside a table line up with the commented line.

Breaking: `getCaretPosition` returns `{ type: "shown", caret }`, `hidden` or `notFound` instead of a position or null.
