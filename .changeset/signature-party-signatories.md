---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-agents": minor
---

A signing party lists everyone who signs for it: `LegalSignatureParty` and `FolioAISignatureParty` are `{ name, signatories: [{ name?, title? }] }`, replacing the single `signatory` and `title`, and the signature table renders one column per party with a signing line per signatory (an empty list leaves one blank line). In `@signatures`, a second `by:` / `name:` line (or `title:` line) inside a party opens the next signatory, and a party named again merges into its first column with a `signature-party-merged` fix. `insertSignatureTable` takes the same shape and rejects a party named twice. The compiler and the editor's signature-table operation now render from one `signatureCellLines` layout.
