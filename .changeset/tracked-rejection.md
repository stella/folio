---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-cli": minor
---

Reject tracked changes as tracked changes of your own. `rejectChange(id, { mode: "tracked" })`, `rejectChanges(ids, { mode: "tracked" })` and `rejectAll({ mode: "tracked" })` resolve another author's change and record a change by the reviewer that reverses it: an insertion becomes a deletion, a deletion an insertion, an added paragraph mark a deleted one and back, and a run, paragraph or paragraph-mark formatting change a change back. Accepting everything gives the rejected document; rejecting the reversals gives the original change accepted. A change with no tracked reversal (a table, cell or section change, one inside another tracked change, or one end of a move without the other) refuses and changes nothing. `reauthorChanges(ids, { author, date })` attributes pending changes to one author. `@stll/docx-core/ops` exports `planCounterRevisions` and `revisionInfosIn`; `folio reject --tracked` and `resolve_changes` with `tracked: true` expose the tracked rejection.
