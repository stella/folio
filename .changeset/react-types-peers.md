---
"@stll/folio-react": minor
---

`@types/react` and `@types/react-dom` are optional peer dependencies instead of dependencies, so the editor's types use the version the app installs. A TypeScript app that has neither package in its own dependencies adds them.
