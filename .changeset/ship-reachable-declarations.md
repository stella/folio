---
"@stll/folio-core": patch
"@stll/folio-vue": patch
---

Ship only the declarations the exports reach. Modules that the exports keep private no longer add type files of their own; every public import resolves its types as before.
