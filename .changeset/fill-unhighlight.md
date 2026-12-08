---
"@stll/folio-cli": minor
---

`folio fill` and `fill_template` take `unhighlight` (`--unhighlight`): each run that held text a field or `replaceText` replaced loses its `w:highlight` and any light highlighter-colored run shading (`w:shd` clear with a yellow, green, cyan, magenta or light gray fill), so a template's "fill me" marking does not carry into the document. Other formatting and other runs stay; the report counts the runs as `unhighlighted`. Without the argument nothing changes.
