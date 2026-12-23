---
"@stll/folio-vue": patch
---

A Vue host that passes one of these callbacks, or listens to the matching event, gets one call where it got two:

- `onChange` (`@change`): one call for each document change.
- `onCommentsChange` (`@comments-change`): one call for each change of the comments, and one for each loaded document whose comments differ from the host's list.
- `onError` (`@error`): one call for each error.
- `onModeChange` (`@mode-change`): one call for each change of the editing mode.

A template may also write them as `:on-change`, `:on-comments-change`, `:on-error` and `:on-mode-change`; `:on-find-result-change` is now called as well.
