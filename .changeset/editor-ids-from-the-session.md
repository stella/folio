---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
"@stll/folio-agents": minor
---

Comment ids and the ids of pasted tracked changes come from the document being edited. The editors kept their own per-process counters beside the editing session, which issued its own ids from the document; now the session is the only source.

Breaking:

- `@stll/folio-core` no longer exports `prosemirror/commentIdAllocator` (`createCommentIdAllocator`, `seedCommentAllocator`, `CommentIdAllocator`, `CommentIdSpaceExhaustedError`) or `prosemirror/commentOps` (`createComment`, `addCommentToRange`, `applyProposedChange`). Create and reply to comments with `applyCanonicalComment`. `PENDING_COMMENT_ID` moves to `prosemirror/commentRecords`.
- `createReply` in `@stll/folio-core` takes the reply's `id` from its caller instead of a `commentIds` allocator. `replyToComment` draws the id from the document's shared id space, so a reply can take id `0`, as a comment the editor creates can.
- `DocxEditorRef` in `@stll/folio-react` and `@stll/folio-vue` has a `replyToComment(parentId, { author, text })` member, and `FolioAgentEditorRefLike` in `@stll/folio-agents` requires it. The editor ref bridge replies through it, so the editing session issues the reply's id; it no longer writes replies through the host's `setComments`.

Pasted HTML `ins` and `del` elements are read as tracked changes in headers, footers and notes as they are in the body. Parsing reads them only once the paste has prepared them.
