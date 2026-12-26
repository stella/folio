---
"@stll/folio-core": patch
---

Write an edited plain text control that is bound to a custom XML part back to that part, and to every other control bound to the same value, so the edit stands when the document is opened again. A control whose text no edit changed writes nothing: formatting, moving or copying it leaves the value of its part.

Covered: controls in a line, around paragraphs and around one table cell, in the body, headers, footers, footnotes and endnotes, with or without a `w:id`. A control filled in over its prompt loses `w:showingPlcHdr`. A control cut and pasted, or dragged, keeps its binding, and of several edited controls on one value the one edited last is written, wherever they were moved. A whole control pasted beside others on its value also keeps the binding: until its text is edited, a save gives it their value, whatever text it was copied with. When the others are deleted and it is the last one on its value, it keeps the text it shows, and a save writes that text, unless it only repeats what a control nobody edited came with. An edited control that is then removed leaves its value to the others. Binding paths may name elements and attributes in any script. Opening fills the same controls, leaves the formatting of a control that already shows its value, reads a prompt mark that is turned off as off, and leaves a control inside a pending tracked change as it is, be that an insertion, deletion or move of text or an insertion or deletion of a table row or cell.

Not covered, each reported by a save diagnostic:

- `boundControlUnwritten`: an edited control whose value no custom XML part takes, because its path is not a plain absolute one, its part is missing or cannot be edited in place, it is bound to document properties, it stands around a table row or several cells, or it is a date, list, checkbox or rich text control.
- `boundControlUnmatched`: a control in or with a pending tracked change, or of several paragraphs, that keeps its own content while another control's edit changed the shared value.
- `boundControlUnbound`: a piece split off a control that stays, written without the binding so that it keeps its text, wherever it is moved or copied. If it is the last control on its value it keeps the binding, and a save writes its text.

Four things to know:

- Accepting or rejecting an older suggestion in a control is an edit of that control, made when it is judged. The text it leaves can replace a value typed since in another control. Judging a change around a whole control is not: the control shows the value of its part when the document is opened again.
- A prompt filled in while suggesting, saved, and rejected after the document is opened again comes back as ordinary text, no longer marked as a prompt.
- While a control is still marked as showing its prompt, text equal to that prompt counts as no value. The prompt of another control is a value like any other.
- When two people in one room edit controls on the same value at the same moment, or one of them undoes such an edit, the files each of them saves can hold different values.

Bound controls in comments are not read, and controls open in the editor show a shared value only once the document is saved and opened again.
