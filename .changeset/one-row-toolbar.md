---
"@stll/folio-core": minor
"@stll/folio-react": minor
---

The React toolbar is one row at every width. The most used tools stay by importance for as long as they fit; all others are named rows of the "…" menu, which reads in the direction of the bar, and the switch between editing and suggesting stands at the end of the bar. While a document has inserted or deleted text, the tools for the previous and next change and for accepting or rejecting one stand in the bar when there is room, and in the menu otherwise. The bar gains buttons for a link, a comment and the highlight color (`onInsertLink`, `onAddComment` and `canAddComment` on `FormattingBar`). An editor whose mode the host fixes names the mode without offering a choice. The style picker shows the name a built-in style is known by, never its id, and the font size shows once it is known.

Breaking: `FormattingBar` drops four props:

- `priorityExtra`: pass the switch between editing and suggesting as `trackingMode`, and any other control as a child.
- `inlineExtra`: pass the controls as children.
- `panelToggles`: pass the toggles as children. Children stand in the bar while they fit and in the "…" menu otherwise.
- `inline`: remove it. The bar is always one row and measures the room it has, so it can stand in a row of yours as it is.
