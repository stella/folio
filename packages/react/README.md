<p align="center">
  <img src="https://raw.githubusercontent.com/stella/folio/main/.github/assets/banner.png" alt="folio" width="100%" />
</p>

# @stll/folio-react

A Word-document editor for the browser. It opens a real `.docx`, lets you edit
it, and writes a real `.docx` back — preserving pagination, tables, headers and
footers, tracked changes, and footnotes.

The React editor is one layer on top of
[`@stll/folio-core`](https://www.npmjs.com/package/@stll/folio-core), the
headless OOXML parser, document model, and page-layout engine.

Part of [stella](https://github.com/stella/stella), an open-source legal workspace.

## Install

```sh
bun add @stll/folio-react react@^19.2.0 react-dom@^19.2.0 use-intl@^4.0.0 \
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

`@stll/folio-core` is installed automatically as a dependency.

## Usage

```tsx
import { DocxEditor } from "@stll/folio-react";
import "@stll/folio-react/editor.css";

export function Editor({ docx }: { docx: ArrayBuffer }) {
  return (
    <DocxEditor
      accessibleName="Document editor"
      documentBuffer={docx}
      onSave={(out) => download(out)}
    />
  );
}
```

The editor renders to the DOM; under SSR, load it from a client-only/dynamic
import.

## Editing engine

Every edit is a typed operation on the OOXML document model, the same one the
headless engine and the agent tools apply. An edit the engine cannot make yet is
refused with a notice instead of being applied partly.

## Password-protected documents

React asks for a password when opening an Agile-encrypted DOCX. Supply
`requestPassword` to replace the built-in prompt entirely. With a callback,
React opens no password dialog, even for unsupported formats or resource
limits. Those errors go to `onError`. The current document stays open, or
the usual error view appears if no document is open.

`requestPassword({ reason, signal })` receives `"required"`, `"incorrect"` or
`"timeout"`. Return the password or `null` to cancel, directly or in a promise.
After `"incorrect"`, return `null` to stop instead of returning the same stored
password again; folio stops after 5 repeated wrong attempts with the same
password and reports the incorrect-password error. A different password resets
the count.
Use the abort signal to dismiss your prompt when the source changes or the
editor unmounts. Supplying a new password while the prompt is open aborts
the prompt and retries with the new value. Clearing the `password` prop to
`undefined` leaves the prompt or current attempt intact. Late answers are ignored.

The editor allows **copy, search and print**. It disables editing, autosave
and collaboration even in editing mode. Both `save()` and `getDocx()` return
`null` because exporting a new DOCX would remove the original protection.
The runtime `Document.editorProtection` field travels with model copies.
Markdown and ProseMirror projections remain readable, just like copied text.
The editor lock leaves displayed text unencrypted, so a host can rebuild a file from it.
A plain DOCX keeps its usual editing and saving behavior.

You can also supply the initial `password` prop. Clear it after opening.
Supplying a new value retries a missing or incorrect password and leaves an
already open document and its edits intact. In `onError`, use
`isDocxEncryptionError(error)` from `@stll/folio-core/docx` to distinguish
`DOCX_PASSWORD_REQUIRED`, `DOCX_PASSWORD_INVALID` and retryable
`DOCX_ENCRYPTION_TIME_LIMIT` from unsupported formats or resource limits.
Keep the password in memory only. Do not store it in a URL or log.

## Read-only review views

```tsx
<DocxEditor
  accessibleName="Document editor"
  documentBuffer={docx}
  readOnly
  reviewDisplayMode="final"
  showCommentHighlights={false}
/>
```

`reviewDisplayMode` accepts `all-markup` (the default), `final` (all pending
changes accepted for display), or `original` (all pending changes rejected for
display). It controls the displayed text, formatting, numbering, table rows,
pagination and search. The controlled prop updates the view without reparsing.
Omit it to let the editor's review selector control the view.

Projected views (`final`, `original`, and Simple Markup in the review selector)
are read-only: typing and replacement are refused. Switch to `all-markup` to
edit. `ref.current.getReadOnlyReason()` returns `review-display-mode`,
`host-read-only`, `viewing-mode`, or `null` when editing is allowed.
`onReadonlyEditAttempt(reason)` receives the exported `EditorReadOnlyReason`
when a user attempts an edit.

`showCommentHighlights` defaults to `true` and independently hides comment
highlights in `all-markup`. Highlights are always hidden in `final` and
`original`. Neither prop changes the document, revisions or comments: saving
or exporting DOCX preserves the same authored document in every view. The
Vue `DocxEditor` exposes the same props. `ReviewDisplayMode` is exported by
both adapters and folio-core; core's `reviewDisplayModeToDisplayMode` selects
the existing `markupView` layout configuration (`final` uses `no-markup`).

## Exports

| Import                         | What it is                                                                                                                                                   |
| ------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `@stll/folio-react`            | the React editor and its components                                                                                                                          |
| `@stll/folio-react/editor.css` | the single bundled stylesheet — import once; it `@import`s the document fonts from `@stll/folio-fonts` (installed as a dep), so no external network requests |

For headless, framework-neutral use (OOXML parsing, the document model, the
layout engine, DOCX ↔ Markdown), depend on `@stll/folio-core` directly.

## Peer dependencies

`react` ^19.2 · `react-dom` ^19.2 · `use-intl` >=4, plus the ProseMirror
and Yjs peers listed in the installation command above.

Keyboard shortcuts default to the editor root. Set `keyboardShortcuts="document"`
only when this editor should own shortcuts across the host page.

## Acknowledgements

folio began as a private fork of [Eigenpal](https://eigenpal.com)'s
[docx-editor](https://github.com/eigenpal/docx-editor) by
[Jedr Blaszyk](https://github.com/jedrazb). The code has since been extended
(mostly to match the needs of stella). After the upstream repository was taken
down, we're publishing folio in case the fork is useful to others as well. The
original license and copyright are preserved in [`NOTICE.md`](./NOTICE.md).

## License

[Apache-2.0](./LICENSE)

See [document search](../../docs/document-search.md) for highlighting, navigation, and result callbacks.
