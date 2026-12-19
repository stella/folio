---
"@stll/folio-core": minor
"@stll/folio-react": minor
---

Remove the `/compat/eigenpal` entry points and the migration codemod. This is a breaking change. Import Core APIs from `@stll/folio-core`, document factories from `@stll/folio-core/utils/createDocument`, and `DocxEditor` and `renderAsync` from `@stll/folio-react`. Replace the legacy locale wrapper with `IntlProvider` from `use-intl` and load messages with `loadFolioMessages` from `@stll/folio-react/messages`. Use `keyboardShortcuts="none"` to disable shortcuts and remove unsupported legacy props.
