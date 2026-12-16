---
"@stll/folio-core": minor
---

`FolioDocxReviewer.save({ reviewHistory: "omit" })` and `removeReviewHistory(buffer)` write a file without the markup folio adds beside tracked changes; a part that may hold it but nests too deep to read rejects with an `XmlResourceLimitError`.
