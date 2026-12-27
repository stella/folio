---
"@stll/docx-core": patch
---

Update the XML parser of the document projection. It now refuses a part that is not well-formed where it declares a namespace: a prefix or the default namespace declared twice on one element, an empty prefix, or the default namespace bound to one of the two URIs XML reserves. It also refuses a reference to a character XML does not allow, as opening the document in the editor does.
