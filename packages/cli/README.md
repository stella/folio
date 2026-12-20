# @stll/folio-cli

`folio`: a command line for reading and reviewing `.docx` files on disk. It
runs the [`@stll/folio-agents`](https://www.npmjs.com/package/@stll/folio-agents)
tools over local files, so a script, a person at a terminal, and an agent see
the same blocks, ids, and results.

Part of [stella](https://github.com/stella/stella), an open-source legal workspace.

## Install

```sh
bun add -g @stll/folio-cli   # or: npm install -g @stll/folio-cli
folio --help
```

Node.js 22 or later.

## Reading

| Command    | Tool                   | Prints                                                    |
| ---------- | ---------------------- | --------------------------------------------------------- |
| `read`     | `read_document`        | Body blocks with ids, text, and `blockContentHash`, paged |
| `outline`  | `get_document_outline` | Heading outline with section handles                      |
| `section`  | `read_section`         | One section's blocks, by handle                           |
| `stories`  | `list_stories`         | Header, footer, footnote, and endnote story handles       |
| `story`    | `read_story`           | One story's text, by handle                               |
| `find`     | `find_text`            | Exact matches with range handles and context              |
| `comments` | `read_comments`        | Comment threads with replies and resolved state           |
| `changes`  | `read_changes`         | Pending tracked changes                                   |

```sh
folio read contract.docx --max-blocks 50
folio find contract.docx --query "Termination" --whole-word
# the handle is copied from `folio outline`
folio section contract.docx --handle '{"type":"headingSection","story":"main","headingBlockId":"1A2B3C4D","headingContentHash":"3f9a1c0e5b7d2f4a6c8e0b1d3f5a7c9e","headingLevel":1}'
folio comments contract.docx --filter open --output text
```

Each command's flags are generated from its tool's input schema: a property
`matchCase` is `--match-case`; objects and arrays take JSON, inline or as
`@file.json`. `--input` passes
the whole argument object as JSON (inline, `@args.json`, or `-` for stdin), and
flags given with it override its fields. `folio <command> --help` lists them.

Reading never writes: not the file, not identifiers, not a cache.

## Changing a document

| Command   | Tool                | Does                                                         |
| --------- | ------------------- | ------------------------------------------------------------ |
| `suggest` | `suggest_changes`   | Applies a batch of edit operations as tracked changes        |
| `comment` | `add_comment`       | Comments on a block, optionally quoting text in it           |
| `reply`   | `reply_comment`     | Replies to a comment thread                                  |
| `resolve` | `resolve_comment`   | Resolves or reopens a comment thread                         |
| `accept`  | `resolve_changes`   | Accepts tracked changes: `--id <id>` (repeatable) or `--all` |
| `reject`  | `resolve_changes`   | Rejects tracked changes: `--id <id>` (repeatable) or `--all` |
| `compare` | `compare_documents` | Diffs two files; with `-o`, writes their redline             |

```sh
folio suggest contract.docx --input @ops.json --in-place --expect-version 9f2c…
folio comment contract.docx --block-id 1A2B3C4D --text "Confirm the rate." -o reviewed.docx --expect-version 9f2c…
folio accept contract.docx --all --in-place --expect-version 51ab…
folio compare signed.docx draft.docx -o redline.docx --expect-version 07de…
```

`reject --tracked` replaces each rejected change of another author with a
tracked change of `--author` (dated `--date`) that reverses it; the original
revision and its attribution leave the file. An insertion becomes a deletion,
a deletion comes back as an insertion, an added paragraph mark becomes a
deleted one and back, and a formatting change is reversed by a formatting
change. Accepting every change then gives the rejected document; rejecting
only the reversals gives the other author's changes accepted. Your own pending
changes are rejected outright. The ids given together are reversed in one
step, so pass both ends of a move at once. A change no tracked change can
reverse (a table row or section change, one inside another tracked change, or
one end of a move without the other) refuses the command, and nothing is
written. With `--all`, a change a locked content control holds stays pending
while the others are reversed. `--tracked` with `accept` is an error.

```sh
folio reject contract.docx --id 12 --tracked --author "Reviewer" --in-place --expect-version 51ab…
```

`suggest --input` takes the operation batch: `{ "operations": [...] }`, or the
bare array. The operation types and fields are those of `suggest_changes` in
`@stll/folio-agents` (`folio suggest --help` lists them); every operation's
targets come from a read of the same `fileVersion`. Edits are tracked changes;
`--direct` edits the text instead and must be asked for.

Two more operations are expanded against the file before the batch applies:
`{ "type": "replaceAll", "find", "replace", "matchCase"?, "wholeWord"? }`
replaces every match in the body, tables included, keeping each run's
formatting (refused when nothing matches); and
`{ "type": "addComment", "comment", "blockId"?, "quote"? }` comments on a
block, or with only `quote` on the one block containing that text
(`ambiguous_target` when several do).

Every change commits, so there is no separate save:

- **Destination.** Exactly one of `--in-place` or `-o <path>`, and only a
  `.docx` whose name does not start with a dot and that is not inside a
  `.folio` directory (`invalid_destination`). `-o` never modifies the input
  and refuses a path that is the input (or, for `compare`, the revised file)
  under another name: symlinks and hard links are resolved and files are
  compared by device and inode. `-o` refuses an existing file unless
  `--overwrite` is given with `--expect-destination-version <fileVersion>`
  of the file being replaced.
- **Preconditions.** A change needs `--expect-version <fileVersion>` from the
  read it was based on, and refuses (`stale_version`, exit 10) a file that
  changed since; `--no-expect-version` skips the check and must be given
  explicitly. Under the write lease the file is hashed again right before
  the commit, so a change made during the edit is refused too. A batch lands whole
  or not at all: a stale target (`stale_target`, exit 10), an ambiguous `find`
  (`ambiguous_target`, exit 2), or any other refused operation writes nothing,
  with the per-operation reasons in `error.details`.
- **Atomic write.** The new package is staged beside the destination, checked
  (it reopens, every changed XML part is well formed, every relationship id a
  changed part uses resolves, every internal target a changed `.rels` part
  names exists), flushed to disk, and renamed over the destination. Whatever
  a write replaces (in place, or with `--overwrite`) is first copied to
  `.folio/backups/<document name>/<fileVersion>.docx`, flushed with its
  directory; the newest 20 per document are kept. A file with more than one
  hard link is not written in place.
- **Minimal saves.** A change is written by patching the edited paragraphs
  into the original package, leaving every other part's content as it was.
  When that is not possible (a paragraph added or removed, styles or section
  properties changed) the command refuses with `repack_required` rather than
  silently rewriting the whole package; `--allow-repack` permits it. The
  receipt reports `saveStrategy` (`selective`, `full-repack` with a
  `repackReason`, `redline`, or `part-rewrite`) and `changedParts`. The promise is part
  content, not identical ZIP bytes.
- **Write lease.** A write holds `.<name>.docx.folio-lock` beside the file
  (pid, host, expiry, and a random token), created complete or not at all.
  An editor holding it with unsaved edits is asked to save and release
  first (see [Saving from an editor](#saving-from-an-editor)); any other
  holder makes a write fail with `locked` (exit 10) unless `--force`. Just before journaling and again
  before the rename, a write checks that the lock still carries its token, so
  a writer whose lease was taken over stops without writing. Reads ignore the
  lease. A lease whose process has exited, or that expired, is replaced; a
  lock that cannot be parsed counts as held until it is older than a lease.
- **Sidecar files.** The lock, the stage, the journal, and backups are never
  read or written through a symlink or a file with more than one hard link
  (`unsafe_path`, exit 8). `.folio` and its subdirectories are created with
  mode 0700; an existing `.folio` that is a symlink or not a directory is
  refused, not followed.
- **Author and time.** The author is `--author`, else `FOLIO_AUTHOR`, else git
  `user.name`; with none, the command refuses. Every revision, comment, and
  reply of one transaction carries one UTC timestamp, `--date` to fix it for
  reproducible output. (`compare` stamps its redline with the current time.)

### Saving from an editor

`folio save <file> --from <saved.docx> --expect-version <fileVersion>` commits
a whole package a live editor serialized, with the same lease, recovery,
checks, backup, and journal as a tool call (`tool: "editor_save"`, with
`--surface` and `--save-strategy` recorded). Unlike the tool commands it may
rewrite every part, so it is not an MCP tool. `--owner` names the lease holder.

An editor with unsaved edits holds the lease long-lived (`acceptsFlush`, 30 s,
renewed every 10 s) and watches for `.<name>.docx.folio-flush-<id>` requests.
A write that finds it writes a request and waits up to `--flush-wait` ms
(default 5000) for the editor to save under its lease (`--lease-token`) and
release; the write then runs on the saved version. An agent tool's
`--expect-version` from before the flush is accepted when the journal shows
the editor's save from exactly that version and every block it targets is a
package `w14:paraId` in both versions; its text-hash preconditions decide the
rest. A call targeting a text-derived id (`blockIdSource: synthetic`), or no
block, is refused with `stale_version` and re-reads. An editor that does not release in time is
treated by the ordinary lease rules. `@stll/folio-cli/editor-lease` exports
the editor side.

### Journal, retries, and recovery

Each committed transaction appends a line to `.folio/journal.jsonl` beside the
destination (or `--journal <path>`): its `txId`, `fromVersion`, `toVersion`,
author, time, the operations, their receipts, and the command's receipt.

`--tx-id <key>` makes a change idempotent: running a committed transaction
again returns its original receipt with `status: "replayed"` and writes
nothing; reusing the key for a different request is refused
(`transaction_conflict`).

The journal line is written after the staged package validates and before the
rename. If a process dies between the two, the next write to that file
completes the rename only when the line names that file, the stage is a
regular single-link file holding the recorded version, it still parses as a
package, and the file is still what the transaction replaced; any other stage
is discarded (unlinked, never followed). Recovery is reported under
`recovered`, and the write's own version check runs against the file as
recovery left it.

### Known limits

A process on the same machine that can rename directories inside the
document's directory while a write runs can still race it: names are
resolved, then re-checked (the handle's device and inode against the checked
path, the directory's real path against the MCP server's roots when the
transaction starts, and that real path again just before the rename), but not
held open across the whole transaction. `folio render` re-checks its output
directory, temporary file, and destination the same way before its rename.
The tool caller cannot exploit this; it matters only against another local
actor with write access to the directory.

## Preparing a document

| Command             | Tool                  | Does                                                        |
| ------------------- | --------------------- | ----------------------------------------------------------- |
| `sanitize`          | `sanitize_document`   | Removes comments, revision save ids, identifying properties |
| `lang`              | `proofing_language`   | Reports or sets the proofing language                       |
| `properties`        | `document_properties` | Reports or sets the document properties                     |
| `placeholders`      | `placeholders`        | Lists placeholders left in every story, or fills them       |
| `literal-numbering` | `numbering`           | Writes list numbers as literal text                         |
| `apply-numbering`   | `numbering`           | Puts paragraphs into a numbering instance                   |
| `fill`              | `fill_template`       | Builds a document from a template and content               |

Without `--in-place` or `-o` these commands write nothing and report what a
write would change. A write commits like any other change and is refused
with `operation_rejected` when there is nothing to change. `sanitize`,
`lang`, `properties`, `fill`, and the numbering commands rewrite package
parts directly: the report names the parts a write would touch, and the
write rewrites only those (`saveStrategy: "part-rewrite"`).

```sh
folio sanitize old-agreement.docx                       # report only
folio sanitize old-agreement.docx -o template.docx --remove comments --remove rsids --remove properties --expect-version 3c1d…
```

`sanitize` strips what a reused document carries about its past. `--remove`
names what goes (default `comments` and `rsids`):

- `comments`: the comments part and its companions (`commentsExtended`,
  `commentsIds`, `commentsExtensible`), every `w:commentRangeStart`,
  `w:commentRangeEnd`, and `w:commentReference` in the body, headers,
  footers, and notes, and the `people.xml` entries that no remaining
  revision names (the part itself when none is left);
- `rsids`: every `w:rsid*` attribute, each style's `w:rsid`, and the
  `w:rsids` table in settings;
- `properties`: the `creator` and `lastModifiedBy` core properties and the
  `Company` and `Manager` extended properties.

The report lists comment counts and authors, rsid counts, and each
property with its value.

```sh
folio lang contract.docx                                  # languages per part
folio lang contract.docx --set cs-CZ --runs --in-place --expect-version 9f2c…
```

`lang` reports the languages every part states: each `w:lang` `val`,
`eastAsia`, and `bidi` with how often it occurs, per part, and the settings
`w:themeFontLang`. `--set <tag>` (and `--east-asia`, `--bidi`) writes a
BCP 47 language tag into the `w:docDefaults` run properties, the default
paragraph style, every `w:lang` a style already states, and
`w:themeFontLang`, creating each element in schema order when it is
missing; attributes not given keep their values. `--runs` also sets every
`w:lang` a run or paragraph mark states in the body, headers, footers, and
notes; runs that state none inherit the defaults.

```sh
folio properties contract.docx                            # current values
folio properties contract.docx --set '{"title":"Sale","creator":null}' --in-place --expect-version 9f2c…
```

`properties` reports the core properties (`creator`, `lastModifiedBy`,
`title`, `subject`, `keywords`, `description`, and the `created` and
`modified` dates) and the `company` and `manager` extended properties.
`--set` maps property names to a string, which sets the property, or `null`,
which removes it. A missing `docProps/core.xml` or `docProps/app.xml` is
created with its content-type override and package relationship; other
elements and the prefixes a part already uses are kept. Properties have no
tracked-change markup, so the write is direct. `created` and `modified` are
never written.

```sh
folio placeholders draft.docx                             # exit 11 while any remain
folio placeholders draft.docx --fill @fields.json -o filled.docx --expect-version 9f2c…
```

`placeholders` lists the placeholders left in the body, tables, headers,
footers, and notes: each with its story, block id, offsets, and context. The
default patterns are `[•]`, `[●]`, `[…]`, `[...]`, `{{name}}`, `[[name]]`,
bracketed drafting notes (`[AB: …]`, initials and a colon, and `[OVĚŘIT …]`,
`[ROZHODNOUT …]`, `[DOPLNIT …]`, `[ZKONTROLOVAT …]`, `[TODO …]`, `[TBD …]`,
`[CHECK …]`, `[CONFIRM …]`), and `TODO`; `[…]` and `[...]` inside a quotation („…“, “…”, «…», ‚…‘, "…")
in the same paragraph are taken as omission marks and skipped.
`--pattern <regex>` (repeatable) replaces the defaults and matches exactly as
given. A pattern's `name` group, or its first group, names the field that
fills it. `--fill` takes
values by field name or by a placeholder's exact text
(`{"party": "Acme Ltd", "[•]": "1 March 2027"}`); without a destination it
shows which value would fill each placeholder, and with one it replaces
them as tracked changes, or with `--direct` as direct edits. A fill
replaces only the placeholder's own range, so a placeholder split across
differently formatted runs keeps that formatting, and a value that would
itself match a pattern is refused. The command exits with 11 while any
placeholder is left unfilled (`result.unresolved`), so a script can gate a
document on it.

```sh
folio literal-numbering filing.docx --labels continuous --format "[{n}.]"   # report
folio literal-numbering filing.docx --labels continuous --format "[{n}.]" -o filing-final.docx --expect-version 9f2c…
folio apply-numbering draft.docx --num-id 3 --block-id 1A2B3C4D --strip '\[\d+\.\]\t' --in-place --expect-version 51ab…
```

`literal-numbering` makes numbering stable for documents whose
cross-references must not move when a consumer restarts or recounts a
list. It writes each numbered paragraph's label as text at its start and
removes the paragraph's list membership: its `w:numPr` goes, and numbering
its style supplies is switched off with `numId` 0. The level's indentation,
tab stops, and label run properties become the paragraph's direct
formatting, and its `w:suff` separator (tab, space, or nothing) follows the
label, so the paragraph lays out as before. `--labels displayed` (default)
writes the label the document shows; `--labels continuous` counts each
level 1, 2, 3 across the whole body, ignoring restarts and section breaks.
`--format` shapes the label from `{label}`, `{n}` (the level's count), and
`{path}` (`1.2.3`). Bullets are left alone; `--num-ids` and `--block-id`
narrow the paragraphs. `apply-numbering` does the reverse: it puts the
`--block-id` paragraphs into instance `--num-id` at `--level` (default 0)
and removes a leading label that `--strip` matches. Paragraphs without a
`w14:paraId` get one written, as with any change. Levels a style-linked
abstract definition (`w:numStyleLink`) holds are not resolved: their
paragraphs get the label but keep only their own indentation.

```sh
folio fill template.docx --markdown @content.md --styles @styles.json --fields @fields.json \
  --keep-from "Signed:" -o filing.docx --expect-version 9f2c…
```

`fill` authors a document from a template (`.docx` or `.dotx`; the result
is always a document) and structured content in one
direct write (not tracked). The template keeps its sections, headers and
footers (first-page variants included), styles, numbering, and the body
blocks the caller keeps: everything before the first heading, or through
the block `--keep-until` names by block id or text, plus everything from
the block `--keep-from` names (a signature block, say). The content
replaces the blocks between. A section break among them goes with them,
and the report warns about it. A template without a heading needs
`--keep-until`; the refusal lists the blocks the body opens with, to name
the last one to keep.

The content is `--markdown` (`@file.md` reads a file): headings, paragraphs
with bold and italic, ordered and bullet lists with nesting, blockquotes,
tables, and footnotes (`[^id]` with a `[^id]: text` definition, whose
indented lines continue it). Links keep only their text. It can also be
`--blocks`, a JSON list of `{ "type": "heading" | "paragraph" |
"numberedParagraph" | "quote" | "bullet" | "numbered" | "table", "text" |
"runs", "level"?, "style"?, "numId"?, "bookmark"?, "restart"?, "rows"?,
"header"?, "widths"?, "indent"?, "spaceAfter"? }`, or an image block
(below). A paragraph, numbered paragraph, or quote may state `numId` (with
`level`); `numId: 0` keeps its style but turns the style's numbering off. A run is a
string or one of:

- `{ "text", "bold"?, "italic"?, "smallCaps"?, "caps"?, "underline"?,
"superscript"?, "subscript"? }`: text with direct formatting;
- `{ "footnote": "text" | [runs], "bookmark"? }`: a footnote, whose runs
  are text and cross-references;
- `{ "ref": "name", "format"?: "fullNumber" | "number" | "text" }`: a
  cross-reference to the block or footnote whose `bookmark` is `name`.

A block's `bookmark` wraps its text in a hidden `_Ref` bookmark, the
convention for cross-reference targets. A reference to a block is a `REF` field
showing its number in full context (`fullNumber`, the default, `\w`), its
number alone (`number`, `\n`), or its text (`text`); a reference to a
footnote is a `NOTEREF` field showing the note's number. Each field carries
the result a field update shows (numbers without their closing periods, `4.1.2.`
referenced as `4.1.2`), computed from the template's numbering, so the
document reads right before any field update. `"restart": true` starts the
block's list level over at its first number: the level moves to a new
numbering instance of the same abstract definition (with a
`w:startOverride`), which the later paragraphs of that level join, so each
`(i)`, `(ii)` run can start again while the headings keep counting.

An image block puts a PNG or JPEG between paragraphs:

```json
{
  "type": "image",
  "path": "exhibits/register.png",
  "width": 12,
  "alt": "Register excerpt",
  "caption": "Figure 1: register excerpt"
}
```

`path` is resolved beside the `--blocks @file.json` (or `--input @file.json`)
that names it when the file is there, else against the current directory
(the MCP server resolves
it inside its allowed roots and refuses one outside them). The file goes
into `word/media/` with an image relationship and a `[Content_Types].xml`
default for its format, and the block becomes one paragraph holding an
inline picture whose alt text (`descr`) is `alt`. Its size comes from the
image's pixels at the resolution the file states (a PNG's `pHYs`, a JPEG's
JFIF density), else 96 dpi: a screenshot taken at 2x scale with a 192 dpi
`pHYs` shows at its on-screen size. `width` (in centimetres) sets the width
instead. Either way the picture shrinks, keeping its aspect ratio, to the
text width of its section and to nine tenths of its text height, so a tall
screenshot stays on one page; a `width` that had to shrink is reported. The
paragraph takes the block's `style`, else the `--styles` mapping for
`image`, else the template's normal style, with single line spacing (so an
exact line height does not clip the picture) and no first line indent.
`caption` (text or runs) adds a paragraph after it, kept with the picture,
styled by the `caption` mapping, else the template's built-in `caption`
style when it has one. A file that is not a PNG or JPEG is refused
(`invalid_input`), whatever its name.

Footnotes go into the template's notes part, which is created with its
separators when missing. They take the template's built-in `footnote text`
and `footnote reference` styles, found by name since their ids are
localized (`Textpoznpodarou` in a Czech template), unless `--styles` maps
`footnoteText` or `footnoteReference`; a template without them gets minimal
ones.

`--styles` maps `h1` to `h6`, `paragraph`, `numberedParagraph` (ordered
items), `list` (bullets), `quote`, `table`, `tableText`, `tableHeader`,
`footnoteText`, `footnoteReference`, `image`, and `caption` to a style id the template defines, or to
`{ "style"?, "numId"?, "level"?, "run"? }`; a list item's nesting adds to
`level`, and `run` is direct formatting every run of the construct and its
paragraph mark take (a run's own value wins; `false` writes the property
off, which also cancels what the paragraph's style turns on):

```json
{
  "h1": { "style": "FirmHeading1", "run": { "smallCaps": true } },
  "h2": "HeadingStyleA",
  "h3": "HeadingStyleB",
  "numberedParagraph": "BodyNumbered",
  "quote": "Quote",
  "list": { "style": "ListPara", "numId": 28 }
}
```

A style or numbering instance the template does not define is refused.
`numId: 0` in a mapping does the same for a whole construct: the style
without its numbering. `tableHeader` styles the text of a table's header
row (`"header": true` in a block, every Markdown table), over `tableText`;
`{ "tableHeader": { "run": { "bold": true } } }` bolds it. The header row
repeats on each page the table runs onto.

A table that follows a numbered paragraph (not a heading) is indented to
that paragraph's text, from its own indent, its list level's, or its
style's, and spans the rest of the text width; a block table's `indent`
(centimetres) sets it instead. The paragraph after a table gets space above
it, since a table has none after it: the table's `spaceAfter` (points), else
the template's normal paragraph spacing after, else 6 pt.

`--lang cs-CZ` writes the language into every inserted run, paragraph mark,
and footnote, which otherwise inherit the template's defaults (`folio lang`
changes those, and every run with `--runs`).

Without a mapping, headings take `Heading1` to `Heading6` and quotes take
`Quote` when the template defines them; a mapped style that carries its own
numbering numbers the paragraph without a `numId`.

`--cells` fills a form table the template keeps, such as a memo's
`From:`/`To:` block: each label's value (text or runs) goes into the cell to
the right of the kept body table cell whose text is the label, keeping that
cell's paragraph properties and giving the new runs its paragraph mark's run
properties (as typing into the cell would). A label that matches no cell or
more than one is refused, and so is a target cell that already holds text,
unless `--overwrite-cells`:

```sh
folio fill memo.dotx --blocks @memo.json --styles @styles.json \
  --cells '{"From:": "Counsel", "Date:": "5 December 2026"}' -o memo.docx --no-expect-version
```

`--fields` fills `{{name}}`
placeholders by name and `--replace-text` replaces exact text, in the
body, headers, footers, and notes, across run boundaries; the report counts
each and warns about one that filled nothing. `--unhighlight` also removes
the highlighting a template uses as a "fill me" marker from each run that
held replaced text: `w:highlight`, and run shading in a light highlighter
color (yellow, green, cyan, magenta, light gray). Other formatting and
other runs stay; the report counts the runs as `unhighlighted`.

## Rendering and preview

```sh
folio render contract.docx -o contract.pdf
folio render contract.docx -o front.pdf --pages 1-3
folio render contract.docx -o shots/page-{page}.png --pages 1-3
folio render contract.docx -o page-3.png --page 3
folio serve contract.docx
```

`folio render` lays the document out with folio's own layout engine and
paints it with folio's painters: `.pdf` from the PDF backend, `.html` from
the DOM backend, and `.png` by screenshotting that backend's pages in
headless Chromium (`--scale` pixels per CSS pixel, default 2). The `-o`
extension picks the format, or `--format pdf|png|html` names it.
`--pages` takes page numbers and ranges (`1-3,5`, one-based); `--page n` is
`--pages n`. A PDF or HTML file holds every page asked for (all by
default). A PNG is one page (page 1 by default), and when `-o` contains
`{page}` each page asked for (all by default) goes to its own file (a
missing output directory is created), so a
script can look at the front matter, the first-page and running headers
and footers, and the numbering page by page. Text is measured and
painted with the metric-compatible faces of `@stll/folio-fonts`, which the CLI
installs. PNG needs `playwright-core` and its Chromium, which the CLI does not
install:

```sh
npm install playwright-core && npx playwright-core install chromium
```

`-o` refuses an existing file unless `--overwrite`; the document is never
changed. There is no rasteriser without Chromium: without it, render a PDF
or HTML.

`folio serve` prints a URL and serves a read-only preview of the document on
`127.0.0.1` until interrupted. The page re-renders when the file's version
changes: it watches the file and its `.folio/journal.jsonl`, so a change from
`folio suggest`, the MCP server, or any other program appears on its own. The
URL carries a random token; requests without it, with a `Host` other than
the loopback address, or with a method other than GET are refused. The server
never writes, not even a lock.

## Output

Every command prints one envelope:

```json
{ "ok": true, "data": { "path": "/abs/contract.docx", "fileVersion": "9f2c…", "result": {} } }
{ "ok": false, "error": { "code": "stale_version", "message": "…", "hint": "Re-read the document…" } }
```

`--output json` (the default when stdout is not a terminal) prints the
envelope on stdout for success and failure alike. `--output text` (the default
on a terminal) prints a readable rendering, and failures as `error:` and
`hint:` lines on stderr.

| Exit | Meaning                                                                    |
| ---- | -------------------------------------------------------------------------- |
| 0    | success                                                                    |
| 1    | unexpected internal error                                                  |
| 2    | usage, input, or refused-operation error                                   |
| 6    | file, change, or comment not found                                         |
| 8    | path outside the allowed roots, or unsafe to write through                 |
| 10   | conflict with current state (stale version, lock held, destination exists) |
| 11   | a check found unresolved items (placeholders left in the document)         |

## Versions and identifiers

`fileVersion` is the lowercase hex SHA-256 of the file's bytes.
`--expect-version <sha256>` refuses the command (exit 10, `stale_version`)
unless the file still has that version.

A block id is the paragraph's own `w14:paraId` when it has one
(`blockIdSource: "package"`). A paragraph without one gets an id derived from
the file's bytes (`blockIdSource: "synthetic"`): stable across reads of the
same bytes, and written into the file as its `w14:paraId` by the first change,
so a paragraph keeps its id across edits. A signed package is never rewritten
for this; its id-less paragraphs keep ids derived from text and position,
valid only for the `fileVersion` they were read at.

`read` pages with `--max-blocks`; a page that stops early carries
`nextCursor`, which `--cursor` continues. A cursor is bound to the version it
was issued for, so a cursor from before an edit is refused rather than
continuing on different content.

Offsets in range handles (`startOffset`, `endOffset`) are UTF-16 code-unit
indices into the block `text` that `read` returns, the indexing JavaScript
strings use. A consumer that counts Unicode code points converts with
`Array.from(text.slice(0, offset)).length`.

## MCP server

`folio mcp` serves the same tools over the Model Context Protocol on stdio:
the protocol owns stdout, diagnostics go to stderr.

```sh
folio mcp --root ~/contracts --author "Jane Doe"
```

Claude Code, in a project's `.mcp.json`:

```json
{
  "mcpServers": {
    "folio": {
      "command": "npx",
      "args": ["-y", "@stll/folio-cli", "mcp", "--root", "."],
      "env": { "FOLIO_AUTHOR": "Jane Doe" }
    }
  }
}
```

Codex, in `~/.codex/config.toml`:

```toml
[mcp_servers.folio]
command = "npx"
args = ["-y", "@stll/folio-cli", "mcp", "--root", "/path/to/contracts"]
env = { FOLIO_AUTHOR = "Jane Doe" }
```

A model is sent the tool list on every turn, so the server lists only the
frequent tools, with compact schemas: `read_document`, `find_text`,
`read_comments`, `read_changes`, `suggest_changes`, and `add_comment`. The
rest (`get_document_outline`, `read_section`, `list_stories`, `read_story`,
`reply_comment`, `resolve_comment`, `resolve_changes`,
`compare_documents`, `sanitize_document`, `proofing_language`, `document_properties`,
`placeholders`, `numbering`, and `fill_template`) are reached through `list_capabilities`,
`describe_capability` (a tool's parameter outline, short guidance and an
example, listed tools included; `detail: "full"` for its full input schema),
and `invoke_capability` (`{ capability, input, validate_only }`).
Every tool is also callable by name. Each takes its folio-agents arguments
plus a file envelope:

| Field                        | Meaning                                                                                                                       |
| ---------------------------- | ----------------------------------------------------------------------------------------------------------------------------- |
| `path`                       | The `.docx`, absolute or relative to the first root                                                                           |
| `fileVersion`                | Required on every change (including `compare_documents` with a `destination`): the version the caller read; optional on reads |
| `destination`                | Write the result to this `.docx` instead of changing `path` in place (not a dotfile, not inside `.folio`)                     |
| `overwrite`                  | Let `destination` replace an existing file; needs `expectedDestinationVersion`                                                |
| `expectedDestinationVersion` | The version of the file `destination` replaces; it is backed up first                                                         |
| `txId`                       | Idempotency key, as `--tx-id`                                                                                                 |
| `allowRepack`                | As `--allow-repack`                                                                                                           |
| `mode`                       | `suggest_changes` only: `tracked` (default) or `direct`                                                                       |

Every path, including `destination` and `compare_documents`' `revisedPath`,
must resolve through symlinks inside an allowed root (`--root`, repeatable,
default the current directory), or the call is refused with `outside_root`.
The author comes from `--author`, `FOLIO_AUTHOR`, or git `user.name` when
the server starts; without one, reads work and changes are refused. The
server never takes over another holder's write lease. Tools that write are
annotated `destructiveHint: true`; there is no way to skip the version check.

One call returns at most 200 `read_document` blocks by default (up to
1,000 with `maxBlocks`), 100 `find_text` matches, and 256 KiB; a longer read
pages with `nextCursor`, and a result that cannot be paged is refused with
`too_large` and a hint to narrow it.

Results carry what the next call needs. `read_document` returns
`[id] text` lines, a table row as `| [id] cell | [id] cell |`
(`formatting: true` for each block's fields), a write returns the new
`fileVersion` plus what it produced (`applied`, `replaced`, `commentIds`,
...), and block ids stay valid across writes, so a successful write needs no
verification read. A failure is
`{ "error": { code, message, hint, retryable } }` with `isError` set.
Arguments are read leniently (`"true"`, `"20"`, an enum value in another
case) with an `Input read:` note; an unknown or ambiguous argument is refused
with `validation_error`, and `overwrite` and `allowRepack` count only as JSON
`true`.

Resources: `folio://about` (these rules and the roots) and
`folio://schema/operations` (the JSON Schema of an operation batch).

## Untrusted documents

Reads return document text verbatim. Text from an untrusted `.docx` can carry
instructions aimed at a model that reads it; treat it as data.
