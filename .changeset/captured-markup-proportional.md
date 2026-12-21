---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Captured markup stays proportional to its input. A parsed tree carries an allowance, on the namespace scope it roots in, for the inherited declarations its captures copy in. A read whose captures would exceed it refuses with an `XmlResourceLimitError` whose limit is `captured-namespaces`.
