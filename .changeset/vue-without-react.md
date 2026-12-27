---
"@stll/folio-vue": minor
"@stll/folio-nuxt": minor
---

`react` is no longer a peer dependency and `use-intl` no longer a dependency. The Vue editor reads folio's message catalogs itself, so a Vue or Nuxt app can remove `react` if it installed it only for folio.
