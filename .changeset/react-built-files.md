---
"@stll/folio-react": minor
---

The npm package ships its built files without a second copy as TypeScript source, about half its former size. The `aot` export condition, which pointed at that source, is gone from this browser package; `@stll/folio-core` and `@stll/docx-core` keep it.
