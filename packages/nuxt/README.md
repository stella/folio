# @stll/folio-nuxt

Nuxt integration for the folio Vue document editor.

## Install

```sh
bun add @stll/folio-nuxt vue@^3.3.0 \
  prosemirror-commands@^1.7.1 prosemirror-dropcursor@^1.8.2 prosemirror-gapcursor@^1.4.1 prosemirror-history@^1.5.0 \
  prosemirror-keymap@^1.2.3 prosemirror-model@^1.25.9 prosemirror-state@^1.4.4 \
  prosemirror-tables@^1.8.5 prosemirror-transform@^1.12.0 prosemirror-view@^1.42.6
```

Install one copy of each ProseMirror peer in the host so schemas, plugins, and
editor states share the same runtime. Only hosts using
`@stll/folio-core/controller/canonicalYjsRoom` need the collaboration peers.
Install them together and share the host's document and awareness instances.

```sh
bun add y-protocols@^1.0.6 yjs@^13.6.33
```

Add `"@stll/folio-nuxt"` to `modules` in `nuxt.config.ts`; the module registers
a client-only `<DocxEditor>` and loads the editor stylesheet.
