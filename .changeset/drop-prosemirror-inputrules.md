---
"@stll/folio-core": patch
"@stll/folio-agents": patch
"@stll/folio-cli": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
"@stll/folio-nuxt": patch
---

List autoformat uses folio's own input-rule plugin, so `prosemirror-inputrules` is no longer a dependency or peer dependency. Its current releases import `prosemirror-model` without declaring it, which broke `bunx @stll/folio-cli` and other isolated installs.
