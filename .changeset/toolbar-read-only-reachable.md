---
"@stll/folio-react": minor
"@stll/folio-core": minor
"@stll/folio-vue": patch
---

Toolbar edit controls stay reachable while the document is read-only: they are `aria-disabled` instead of natively disabled, stay focusable, describe the read-only reason, and report activation through `onReadonlyEditAttempt` instead of acting; dropdown pickers open no popup. `FormattingBar` replaces `disabled` with `readOnly: { reason, onEditAttempt } | null` (`ToolbarReadOnly` from `@stll/folio-core/managers/EditorModeManager`). Injected `Button` components must forward `aria-disabled`, and injected `Popover.Trigger` components `aria-label`. Zoom stays usable while read-only, and formatting shortcuts pressed while read-only report the attempt too.
