---
"@stll/folio-core": patch
---

Write an edited plain text control that is bound to a custom XML part back to that part, and to every other control bound to the same value, so the edit stands when the document is opened again. A control no edit changed writes nothing.

Covered: controls in a line, around paragraphs and around one table cell, in the body, headers, footers, footnotes and endnotes, with or without a `w:id`. A control filled in over its prompt loses `w:showingPlcHdr`. A control cut and pasted keeps its binding, and an edited control that is then removed leaves its value to the others. Binding paths may name elements and attributes in any script. Opening fills the same controls, leaves the formatting of a control that already shows its value, and leaves a control inside a pending tracked insertion as it is.

Not covered, each reported by a save diagnostic:

- `boundControlUnwritten`: an edited control whose value no custom XML part takes, because its path is not a plain absolute one, its part is missing or cannot be edited in place, it is bound to document properties, it stands around a table row or several cells, or it is a date, list, checkbox or rich text control.
- `boundControlUnmatched`: a control with a pending tracked change, or of several paragraphs, that keeps its own content while another control's edit changed the shared value.
- `boundControlUnbound`: a piece an edit split off a control that stays, or a pasted copy with text of its own beside one, written without the binding so that it keeps its text.

Bound controls in comments are not read, and controls open in the editor show a shared value only once the document is saved and opened again.
