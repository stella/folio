---
"@stll/folio-cli": patch
---

`folio placeholders` no longer reports `[…]` or `[...]` inside a quotation by default: there they mark an omission from the quoted text, not a blank. Explicit `--pattern`s still match as given.
