# Document operation batches

`applyDocumentOperations` takes a batch: a list of document operations sent in
one call. This page states what a batch means.

## The rule

A batch gives exactly what the same operations give as separate calls, one per
operation, in the order listed. The same holds for any split of the list into
calls. Equal are:

- the document: words, properties, structure, comments and pending revisions;
- each operation's result: applied, or skipped, and the reason;
- what accepting or rejecting one operation's revisions does.

One limit counts per call: comparing long texts word by word. Past it, a
replacement is marked as one deletion and one insertion instead of word by
word. The operations of a batch share the limit in the order listed.

A batch has one author and one date, so the calls it equals are calls that
carry the same ones. A pending record can be taken over by an edit of its own
author and date, where a later call would be refused.

Ids allocated for revisions, comments, suggestions and new paragraphs may
differ. A batch is one undo step and advances the document version once.

No skip reason is particular to batches, except in an `atomic` batch: where
every operation applies, it gives the same result; otherwise every operation
is skipped, those without a reason of their own with `atomicBatchRejected`.

## Binding

Every address in a batch names the document as it was read, whatever the
operations listed before it do:

- a block id names a block of that document;
- a range names those characters of it;
- `find` is searched for once, in that document. Words an earlier operation
  writes neither match nor make it ambiguous;
- `blockContentHash` and `documentVersion` are checked against it.

An operation that names nothing there is skipped as it would be alone.

## Translation

When an operation's turn comes, its address is carried through the effects of
the operations that applied before it. A skipped operation has no effects. A
tracked deletion leaves its words and its paragraph in place until it is
accepted, so addresses into them stay where they were.

### Paragraph identity

| Earlier operation, applied directly       | Afterwards                                                                                                        |
| ----------------------------------------- | ----------------------------------------------------------------------------------------------------------------- |
| `deleteBlock(P)`                          | P is gone.                                                                                                        |
| `deleteBlock(C)`, C last in its container | C is gone. The paragraph before it, B, is stored under C's id, and an operation of the batch naming B follows it. |
| `mergeBlockWithNext(A)`, joining A and B  | The joined paragraph keeps B's id; A's is retired.                                                                |
| `splitBlock(P)`                           | The first half keeps P's id; the second half is a new paragraph.                                                  |

An operation on a paragraph that is gone or retired is skipped with
`missingBlock`. Receipts report these changes as `paragraphIdentity`.

A tracked operation retires no id until it is accepted, except where it
deletes a paragraph that is itself a pending insertion of the same author:
that paragraph goes at once.

### Ranges and offsets

A range follows its characters, through joins and splits. It holds as long as
all of them stand, in one paragraph, with nothing put strictly between them;
otherwise the operation is skipped with `removedContent`. A range is never
narrowed, and equal words written back do not restore it.

An offset names the character after it: where an earlier operation removed that
character, the operation is skipped with `removedContent`.

An insertion at an offset lands after what an earlier operation put at the
same offset, so insertions at one point stand in the order listed.

Comment references, comment range boundaries and bookmarks have no width: one
put inside a range by an earlier operation is not content between its
characters, and the range still holds. A range that is moved or replaced keeps
the comments and bookmarks a separate call would keep.

Example: comment on words 2 and 3, then replace words 3 and 4. Both apply, and
the comment stays.

### Gaps

`insertBeforeBlock`, `insertAfterBlock`, `insertTable`,
`insertSignatureTable` and `insertTableRow` name a gap beside their anchor:

- after B: after the last block the batch already put right after B, else
  after B;
- before B: right before B;
- where B is gone: the place it left, reached from the block before it (for
  "after") or the block after it (for "before"), inside the same container. A
  comment that starts right before a table stays after a block put before a
  paragraph that stood there.

A block that goes beside a table (`insertTable`, `insertSignatureTable`,
`tablePlacement: "besideTable"`) names the table through a paragraph in it, and
stays beside that table when the paragraph is gone.

Example: `insertAfterBlock(A, "X")`, `insertAfterBlock(A, "Y")` leaves A, X, Y.
With B followed by C, `insertBeforeBlock(C, "Y")`, `insertAfterBlock(B, "X")`
leaves B, X, Y, C: X goes right after B, as a separate call puts it.

What the insertion copies, such as paragraph properties, is what a separate
call copies there at that moment.

### Tables

A paragraph in a table names its table, row, column and cell. These follow the
table, not the paragraph:

- deleting the row or column that held the paragraph leaves the table
  addressable;
- a column is moved by the columns inserted and deleted before it. Where no
  cell begins at it any more, the operation is skipped with `missingBlock`;
- whether `cellTexts` fits is checked against the table as it stands then.

### Moves

One `deleteBlock` and one `insertBeforeBlock` or `insertAfterBlock` with the
same `moveId` are one move. It takes effect where the later of the two is
listed; operations between them still find the block at its source. Any other
use of `moveId`, and a pair of which one half is skipped, runs as plain
operations and is reported as `unpairedMove`.

## Revisions

A revision an earlier operation wrote is an existing revision to every later
one. Where a separate call would be refused because of it, or because
accepting all changes would lose content the document holds by then, the batch
refuses the same operation. That includes content the batch added.

Example, tracked, with the last paragraph C pending deletion:
`commentOnBlock(C)`, `deleteBlock(B)`. The deletion is refused with
`invalidResult`, since accepting all changes would lose the comment.
