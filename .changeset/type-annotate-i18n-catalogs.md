---
"@stll/folio-core": patch
---

Annotate generated `CATALOGS` as `Readonly<Record<FolioLocale, FolioMessages>>` instead of `as const` to avoid inferring thousands of literal types across all 18 locales.
