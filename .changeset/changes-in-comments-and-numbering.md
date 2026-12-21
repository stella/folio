---
"@stll/folio-core": minor
"@stll/folio-agents": minor
---

`getChanges` also lists the tracked changes of comments, of numbering definitions, and of any other part of the package, so every record the package states is listed.

- A change inside a comment names the comment (`{ type: "comment", commentId }`), and one in the numbering names its definition (`{ type: "numbering", definition }`): an abstract definition or a numbering instance.
- A change in a part no other kind names, such as a glossary document, names the part by its path (`{ type: "package", path }`).
- These changes have type `unsupported`: `acceptAll` and `rejectAll` leave them and report them in `skipped`, and a save keeps them.

Breaking: `FolioReviewPart` has the new members `comment`, `numbering` and `package`. Code that switches over a part's type needs a case for each.
