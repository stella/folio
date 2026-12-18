---
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Apply the Vue editor's image wrap, rotate, flip, properties and replace edits through the core image commands, so a preserved drawing or a group preview keeps its markup and an ordinary picture keeps its authored rotation.

`insertImageFromFile` and the new `replaceImageFromFile` resolve to a `Result`: an image file that fails validation or cannot be read is an `ImageFileError`, which the React and Vue editors pass to `onError`.

`captureInlinePositionEmu` and `toolbarValueToLayoutTarget` are removed from `@stll/folio-core/layout-painter/imageLayout`.
