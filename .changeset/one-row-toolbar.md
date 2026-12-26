---
"@stll/folio-core": minor
"@stll/folio-react": minor
---

The React toolbar is one row at every width. The most used tools stay by importance for as long as they fit; all others are named rows of the "…" menu, which reads in the direction of the bar, and the switch between editing and suggesting stands at the end of the bar. While a document has inserted or deleted text, the tools for the previous and next change and for accepting or rejecting one stand in the bar when there is room, and in the menu otherwise. The bar gains buttons for a link, a comment and the highlight color. `FormattingBar` takes `trackingMode`, `onInsertLink`, `onAddComment` and `canAddComment` in place of `priorityExtra`, `inlineExtra` and `panelToggles`; children stand in the bar while they fit and in the menu otherwise. An editor whose mode the host fixes names the mode without offering a choice. The style picker shows the name of a style as Word does, never its id, and the font size shows once it is known.
