---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

Attributes in a namespace the canonical table cannot spell are kept with their namespace. A document gives each such namespace one prefix across its parts, in `DocxPackage.foreignNamespaces`. A read and a new document claim it with `claimForeignNamespaces`, and every op admits the namespaces its payload brings before it applies. A save declares each namespace once per part, on the part's root.

One rule says which attribute records a save can write, `isWritablePreservedAttribute` in `@stll/docx-core/model`: an XML local name, and no namespace, a canonical one, or another a prefix can bind, with a `foreignNamespace` record exactly when it is not canonical. Apply refuses an op carrying any other record (`invalidOperation`), so a save never refuses what an op brought in. The extension namespace URIs a rebuilt part binds now live in `EXTENSION_NS` (`@stll/docx-core/xml/namespaces`), with `CANONICAL_NAMESPACE_PREFIX` derived from both tables.
