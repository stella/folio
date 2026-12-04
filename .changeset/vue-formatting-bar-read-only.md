---
"@stll/folio-vue": minor
---

Vue toolbar edit controls stay reachable while the document is read-only, as in React: `Toolbar`, `TableToolbar` and `FormattingBar` render them `aria-disabled` instead of natively disabled, keep them focusable, name the read-only reason in the tooltip, and report a press or an editing shortcut through `onReadonlyEditAttempt` once instead of acting. Pickers show their current value, with no menu to open, and keep keyboard focus when editing resumes. `FormattingBar` replaces `disabled` with `readOnly: ToolbarReadOnly | null`; `TableToolbar` takes the same `readOnly`. The exported `StylePicker`, `AlignmentButtons`, `ListButtons`, `IconGridDropdown`, `ImageWrapDropdown`, `ImageTransformDropdown`, `TableBorderPicker`, `TableBorderWidthPicker`, `TableBorderColorPicker`, `TableCellFillPicker` and `TableMoreDropdown` replace `disabled` with `readOnlyGate`. Zoom, panel toggles, the markup display mode and the editing-mode dropdown stay usable.
