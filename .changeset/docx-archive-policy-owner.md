---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-cli": patch
---

Move the DOCX archive policy (entry, size and ratio bounds, and the repair of an end record cut off after its entry counts) into `@stll/docx-core/zip` (`readDocxZip`, `readDocxPackage`, `readDocxPackageDirectory`), and read every package through it: parse, bounded archive, comparison, package validation, metadata privacy and the CLI now admit the same packages. A compound file without an encrypted package, such as a legacy `.doc`, is refused as `DOCX_LEGACY_FORMAT` (and `legacy-container` in conformance reports) rather than as password-protected.
