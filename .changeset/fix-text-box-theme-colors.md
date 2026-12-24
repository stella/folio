---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Keep the authored DrawingML color of a shape or text box fill, outline and gradient stop through an edit, and resolve theme colors through the document's `w:clrSchemeMapping` in the body, headers, footers and notes.

A copied shape or text box keeps its authored paint within its document, and pastes into another document with the colors its own theme gives.

The `shape` and `textBox` nodes carry one `fill` and one `outlineColor` attribute. They replace `fillColor`, `fillColorValue`, `fillType`, `gradientFill`, `gradientType`, `gradientAngle`, `gradientStops` and `outlineColorValue`.
