---
"@stll/folio-react": patch
---

The default dialogs, menus, popovers, selects, inputs, checkboxes and color picker now load on first use instead of with the editor, so mounting the editor loads about 85 kB (gzip) less JavaScript. Components injected through `components` are unchanged and never wait for the defaults.
