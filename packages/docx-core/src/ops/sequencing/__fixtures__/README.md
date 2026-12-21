# Sequencing wire fixtures

`batches-v20.json` and `ops/__tests__/__fixtures__/ops-v20.json` pin the
current semantic operation schema. Version 20 adds `setDrawing`, which sets
the editable image of one drawing (its size, wrap, position, names or alt
text), addressed by the drawing's unit in its paragraph. Its
envelopes are otherwise those of version 19.

Version 19 and older envelopes receive `unsupportedSchema`.

`batches-v19.json` and `ops/__tests__/__fixtures__/ops-v19.json` pin
version 19. Version 19 adds `setCustomXmlMarkup`,
which wraps blocks in a custom XML element, takes an element's tags away or
sets the element's own tracked records (the ranges around it recording the
insertion and deletion of its tags), and an optional `revision` stamp on
`setParagraphReview`, which reports the records it adds as the operation's
revisions. Its envelopes are otherwise those of version 18.

`batches-v18.json` and `ops/__tests__/__fixtures__/ops-v18.json` pin
version 18. Version 18 adds `comments` and
`newCommentIds` to `insertContent`: a comment owns one range, so a pasted
anchor of a kind its comment already has standing takes a fresh comment id
and a copy of the thread the insertion carries, or is left out without one.
Its envelopes are otherwise those of version 17.

Version 17 and older envelopes receive `unsupportedSchema`.

`batches-v17.json` and `ops/__tests__/__fixtures__/ops-v17.json` pin
version 17. Version 17 adds the `containerStart`
insertion point: paragraphs or a table before the first block of the block
list holding a named paragraph, where that block holds no paragraph to name
it by (an empty content control). It records a block-scoped effect, like a
table-side insertion. Tracked, it needs a following paragraph, a proven table
boundary or a block its mark neither joins nor runs into. Its envelopes are
otherwise those of version 16.

Version 16 and older envelopes receive `unsupportedSchema`.

`batches-v16.json` and `ops/__tests__/__fixtures__/ops-v16.json` pin version
16. Version 16 adds `createdSince` to
`restoreCommentState`: a restoration rebased over concurrent creations of
comments anchored outside its paragraphs keeps them. Its envelopes are
otherwise those of version 15.

Version 15 and older envelopes receive `unsupportedSchema`.

`batches-v15.json` and `ops/__tests__/__fixtures__/ops-v15.json` pin version
15, which adds paragraph insertion at
`beforeTable`/`afterTable` boundaries and exact empty paragraph replacements.
Table-side insertions record block-scoped effects; existing paragraph-relative
insertions keep their positional effect and payload meaning.

Version 14 and older envelopes receive `unsupportedSchema`. No automatic
conversion or live schema upgrade is performed. Historical fixtures remain
unchanged. The DOCX model and Yjs attribute schema are separate and unchanged
by this operation-schema cutover.

Tracked table-side insertion requires a surviving paragraph for its review
inverse and a proved following boundary: a paragraph, a section-free table
receiver with a paragraph terminator, or a section-free pending-review table.
After a table that ends a block content control's content short of its
container's end, the paragraph stays inside the control: rejecting removes it
and leaves the control ending in its table.
Section, ambiguous-structure, terminal, opaque and standing-range boundaries
that cannot prove reversible review refuse before publication. Direct insertion
and the existing paragraph-relative variants retain their behavior.
Tracked table-side insertion also refuses an earlier explicit first-paragraph
source owner in its containing block list, including across pending tables.
Independent review cannot safely encode that conditional mark ownership.
Owners in ancestor or sibling block lists do not trigger this boundary.

Empty replacements need a surviving local insertion boundary and preserve cell
terminators and section endpoints. They refuse captured container-final marks,
which ordinary insertion cannot place, and explicitly owned empty paragraph
formatting, which its canonicalization could not restore exactly. New table-side
insertion uses the same final-mark admission rule as paragraph-side insertion;
existing exact source-restoration and nonempty replacement paths are unchanged.

`batches-v14.json` and `ops/__tests__/__fixtures__/ops-v14.json` pin version 14,
which adds complete section-view snapshots to story lifecycle inverses when
section presence or count changes.

`batches-v13.json` and `ops/__tests__/__fixtures__/ops-v13.json` pin
version 13, which records a direct deletion's kept note mark as its
effect, and its envelopes are otherwise those of version 12.

`batches-v12.json` and `ops/__tests__/__fixtures__/ops-v12.json` pin
version 12, which adds `setContentControl`, which sets a block-level
content control's properties by its id; its envelopes are otherwise those of
version 11.

`batches-v11.json` and `ops-v11.json` pin version 11, which records a
sequenced direct format's cut records as its effect; its envelopes are otherwise
those of version 10.

`batches-v9.json` pins accepted sequencing envelopes. It pairs with
`ops/__tests__/__fixtures__/ops-v9.json`, which includes clipboard package
resources alongside the schema-8 semantic table operations. The shipped
`batches-v8.json` and `ops-v8.json` fixtures remain unchanged. Older schema
envelopes receive a structured `unsupportedSchema` refusal.

Table operations decode alone and beside text operations. Their block-scoped
sequenced effects identify affected paragraphs and source-table aliases.
Independent edits commute; competing structural edits of one table receive
`tableRequiresExclusiveEdit`. Decoder and scope tests derive their exercised
operation kinds from the wire fixtures.
