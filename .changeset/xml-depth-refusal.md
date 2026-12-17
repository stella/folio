---
"@stll/docx-core": minor
---

`XmlRefusal` names nesting past the depth limit as `{ type: "depth" }`, and `parseStreamingXml`, `parseStreamingXmlWithSourceRanges` and `parseStreamingXmlWithIdentityVisitor` return the refusal.
