---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

Attributes in a namespace the canonical table cannot spell are kept with their namespace. A document gives each such namespace one prefix across its parts, in `DocxPackage.foreignNamespaces`. A read and a new document claim it with `claimForeignNamespaces`, and every op admits the namespaces its payload brings before it applies. A save declares each namespace once per part, on the part's root.

One rule says which attribute records a save can write, `isWritablePreservedAttribute` in `@stll/docx-core/model`: an XML local name, and no namespace, a canonical one, or another a prefix can bind, with a `foreignNamespace` record exactly when it is not canonical. Apply refuses an op carrying any other record (`invalidOperation`), so a save never refuses what an op brought in. The extension namespace URIs a rebuilt part binds now live in `EXTENSION_NS` (`@stll/docx-core/xml/namespaces`), with `CANONICAL_NAMESPACE_PREFIX` derived from both tables.

A style, numbering definition or numbering root attribute spliced into a kept part binds its prefixes on that part's root, under a fresh prefix where the root binds the record's own to another namespace. A save refuses to write an XML part that is not well-formed or uses a prefix nothing binds, including one an `mc:Ignorable` or `mc:MustUnderstand` lists, unless the part already had that issue when read. `ZipEntry.origin` (`ZIP_ENTRY_ORIGINS` in `@stll/docx-core/zip`) tells an entry still holding the bytes it was read with from one written since, and `wellFormedXmlIssue` with `require-bound-prefixes` now checks the prefixes markup-compatibility lists name. Updating the modified date changes its value only, keeping the element's attributes as written.
