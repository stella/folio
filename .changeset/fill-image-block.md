---
"@stll/folio-cli": minor
---

`folio fill` and `fill_template` take an image block, `{ type: "image", path, width?, style?, alt?, caption? }`: a PNG or JPEG placed inline between paragraphs, sized from its pixels and stated resolution (96 dpi otherwise) or to `width` in centimetres, and shrunk to the section's text width and height. The paragraph takes the block's style, the `image` style mapping or the normal style; an optional caption follows in the `caption` mapping or the built-in caption style. The MCP server resolves the image path inside its allowed roots.
