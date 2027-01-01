<p align="center">
  <img src="https://raw.githubusercontent.com/stella/folio/main/.github/assets/banner.png" alt="folio" width="100%" />
</p>

# @stll/folio-core

The headless DOCX engine behind [folio](https://github.com/stella/folio). It
reads a `.docx` into a typed OOXML model, applies every edit as a validated
operation on that model, paginates it, and writes a valid `.docx` back. Parts
of the package that no edit touched are written back byte for byte.

Typing in the editor, tracked changes, comments, AI suggestions, collaborative
edits and server-side review all go through the same operations, so the same
edit gives the same document wherever it runs. An edit the engine cannot make
is refused whole, never half-applied. In the browser editors, ProseMirror
handles keyboard input and selection; the document model is the source of
truth, and folio lays out and paints the pages itself.

There is **no React** in the import graph, so the core runs on a server or under
any framework. The React editor lives in
[`@stll/folio-react`](https://www.npmjs.com/package/@stll/folio-react), and the
Vue editor lives in [`@stll/folio-vue`](https://www.npmjs.com/package/@stll/folio-vue).

Part of [stella](https://github.com/stella/stella), an open-source legal workspace.

## Install

```sh
bun add @stll/folio-core \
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

## Exports

| Import                      | What it is                                                                                                                                                         |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `@stll/folio-core`          | the headless public API — document creation, representation-neutral comparison, the document model, AI-suggestion primitives, and editor decoration plugins        |
| `@stll/folio-core/markdown` | DOCX ↔ Markdown conversion                                                                                                                                         |
| `@stll/folio-core/server`   | DOM-free document review, explicit tracked edits, comparison, creation, and package helpers                                                                        |
| `@stll/folio-core/redline`  | Compare two `.docx` buffers and generate a native Word redline                                                                                                     |
| `@stll/folio-core/*`        | the source-mirrored module tree (e.g. `@stll/folio-core/types/document`, `@stll/folio-core/prosemirror/schema`) for adapters that need lower-level building blocks |

## Physical pages of body paragraphs

Use the block IDs from the reviewer to look up the first and last physical
page of a paragraph, including paragraphs in table cells. Page numbers start
at one regardless of how the document labels its pages.

```ts
import { docxBlockPages } from "@stll/folio-core/docx-block-pages";
import { DEFAULT_FIELD_CLOCK } from "@stll/folio-core/fields/fieldClock";
import { folioFontFiles } from "@stll/folio-fonts/node";

const result = await docxBlockPages(bytes, {
  fonts: folioFontFiles,
  clock: DEFAULT_FIELD_CLOCK,
});
if (result.isOk()) {
  const { pageByBlockId, substitutions, gaps } = result.value;
  console.log(pageByBlockId[blockId]?.first, substitutions, gaps);
}
```

When a table row splits across pages, the range can include one extra page for
text rotated by an angle other than a multiple of 90 degrees, including text in a
rotated box inside another box. A paragraph containing only an anchored picture
or drawing may have no entry.

A block with no rendered line has no entry. Font substitutions and differences
in text measurement can move a line across a page break. Match the reader's
fonts and field clock. Cache the result with the document version, font set,
clock and engine version (`docxBlockPagesVersion`).

## Password-protected documents

The core API `openEditorDocx(bytes, { password })` from
`@stll/folio-core/docx/openEditorDocx` opens Agile-encrypted DOCX files in a
read-only session. Editing and DOCX export are unavailable. The React and Vue
editors open these files for reading; their READMEs describe the password prompt.

Hosts can check `isProtectedDocument(document)` from `@stll/docx-core/model`.
The session exposes readable text, so a host can rebuild a file from it.
The policy does not cover hosts that import individual source files directly.

## Review display configuration

`ReviewDisplayMode` is `all-markup | final | original`.
`reviewDisplayModeToDisplayMode` in `managers/reviewDisplayMode` maps it to the
layout pipeline's `markupView` input. The shared projection reuses the
accept-all/reject-all resolver without changing editor state. Layout and
search consume that projection; saved DOCX always uses the authored state.
`getEditorReadOnlyReason` in `managers/EditorModeManager` makes projected review
views read-only. Both adapters expose the resulting `EditorReadOnlyReason`
through `getReadOnlyReason()` and `onReadonlyEditAttempt(reason)`.
`showCommentHighlights` on the layout pipeline defaults to `true`; final
(`no-markup`) and original suppress comment highlights regardless of it.

## New documents and reusable style sets

Create a legal-shaped blank document with the built-in preset:

```ts
import {
  createDocx,
  createEmptyDocument,
  createStellaStyleDocumentPreset,
} from "@stll/folio-core";

const document = createEmptyDocument({
  preset: createStellaStyleDocumentPreset(),
});
const docx = await createDocx(document);
```

A document built from scratch states no author and no application unless the
host names them. Pass either to write it:

```ts
const docx = await createDocx(document, {
  creator: "Marie Nováková",
  application: "Example Host",
});
```

`creator` becomes `dc:creator` in `docProps/core.xml`; `application` becomes
`Application` in `docProps/app.xml`, alongside the `AppVersion` the schema
form requires. An omitted value writes no element at all. Both are ignored for
a document that carries a source package: that package keeps the properties it
already states.

Style sets are content-free JSON values. Inspect a source file before presenting
styles for selection, extract the selected dependency closure, persist the
result, and load it into any later document:

```ts
import {
  createEmptyDocument,
  extractDocumentStyleSetFromDocx,
  inspectDocumentStylesFromDocx,
} from "@stll/folio-core";

const catalog = await inspectDocumentStylesFromDocx(sourceDocx);
const styleSet = await extractDocumentStyleSetFromDocx(sourceDocx, {
  name: "Firm contract styles",
  styleIds: catalog.styles
    .filter(({ role }) => role === "default" || role === "quick")
    .map(({ styleId }) => styleId),
});

const document = createEmptyDocument({ styleSet });
```

Extraction excludes document content, metadata, relationships, media, comments,
and revision data. It keeps only the selected styles and the numbering, theme,
font-table, and settings data required to reproduce their formatting.

## Representation-neutral comparison

`compareContent` compares ordered blocks from any document model without first
serializing them to another format. Map durable source anchors to stable block
IDs and include structural ancestry when blocks live in containers:

```ts
import { compareContent, type FolioContentBlock } from "@stll/folio-core";

type SourceBlock = {
  anchorId: string;
  type: "clause" | "heading";
  text: string;
  sectionId: string;
};

type ComparableSourceBlock = FolioContentBlock<SourceBlock["type"]> & {
  source: SourceBlock;
};

const toFolioBlocks = (blocks: readonly SourceBlock[]) =>
  blocks.map(
    (source) =>
      ({
        id: source.anchorId,
        idStability: "stable",
        kind: source.type,
        text: source.text,
        containerPath: [{ kind: "section", id: source.sectionId }],
        source,
      }) satisfies ComparableSourceBlock,
  );

const result = compareContent({
  base: { blocks: toFolioBlocks(baseRevision) },
  revised: { blocks: toFolioBlocks(revisedRevision) },
});
if (result.isErr()) throw result.error;

for (const event of result.value.events) {
  renderComparisonEvent(event);
  const revisedSource = event.revisedBlocks.at(0)?.source;
  if (revisedSource) persistSourceAnchor(revisedSource.anchorId);
}

const rejectedBlocks = result.value.events.flatMap(
  ({ baseBlocks }) => baseBlocks,
);
const acceptedBlocks = result.value.events.flatMap(
  ({ revisedBlocks }) => revisedBlocks,
);
```

Events retain the caller's complete block subtype, including custom metadata,
and are already in full-document render order. Modified and edited-move segments
use UTF-16 offsets compatible with JavaScript string slicing; move halves share
a `moveId`, and table row or column events reference their grouped entry in
`structuralChanges`. `FOLIO_CONTENT_COMPARISON_LIMITS` publishes the block,
text, attribute, container, run, and result ceilings. Input ceilings are
checked before alignment; the result ceiling returns the same typed
`FolioContentComparisonLimitError` while constructing the ordered stream.

## Native Word redlines

Generate a reviewable `.docx` whose text and supported inline-formatting
differences are native tracked changes:

```ts
import { generateRedlineDocx } from "@stll/folio-core/redline";

const result = await generateRedlineDocx(originalDocx, revisedDocx, {
  author: "Reviewer",
});

await store(result.buffer);
console.log(result.applied, result.skipped, result.unprocessedStories);
```

For deterministic operations against one document, use `FolioDocxReviewer`
from `@stll/folio-core/server`. Its operations default to tracked changes and
can be enumerated, accepted, or rejected before saving. `getChanges()` includes
inline edits, formatting, paragraph marks, and paragraph, section, table, row,
and cell property changes.

### Pending suggestions

Apply operations in `"suggested"` mode to show proposed edits without writing
them into the DOCX. Persist `reviewer.exportPendingSuggestions()` in a host store
as JSON alongside the document. After reopening the saved DOCX, call
`reopened.loadPendingSuggestions(records)` to revalidate and restage them:

```ts
import type { FolioPendingSuggestionRecord } from "@stll/folio-core/ai-edits";
import { FolioDocxReviewer } from "@stll/folio-core/server";

const records: FolioPendingSuggestionRecord[] =
  reviewer.exportPendingSuggestions();
await saveRecords(records);
const reopened = await FolioDocxReviewer.fromBuffer(savedDocx, {
  author: "Reviewer",
});
const results = reopened.loadPendingSuggestions(await loadRecords());
```

Each result is `restaged` or `stale` with a reason. A stale record leaves the
document untouched; the host should keep it for review. The host must scope
stored records to its document identity and authorized owner before loading them.
`acceptAll()` resolves ordinary tracked changes and leaves suggestions pending. Use
`acceptSuggestion(suggestionId)` to commit one explicitly.

## License

[Apache-2.0](./LICENSE)

folio began as a private fork of [Eigenpal](https://eigenpal.com)'s
[docx-editor](https://github.com/eigenpal/docx-editor); the original license and
copyright are preserved in [`NOTICE.md`](./NOTICE.md).
