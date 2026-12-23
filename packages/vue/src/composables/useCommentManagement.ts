/**
 * useCommentManagement — comment thread state + mutation handlers for the Vue
 * adapter, wired to core's comment ops. Mirrors the React adapter's
 * useFolioComments + the sidebar mutation callbacks in DocxEditor.tsx, adapted
 * to our core primitives:
 *   - comment ids:        issued by the editing session (applyCanonicalComment)
 *   - accept / reject:    revision-scoped canonical review
 *                         (by-id path) or range-based acceptChange / rejectChange
 *                         (raw selection path)
 *
 * Controlled (`comments` prop set) vs uncontrolled: when controlled, the thread
 * list is read from the prop and every mutation only routes through
 * `onCommentsChange`; when uncontrolled it also updates internal state and seeds
 * from the loaded document.
 */

import type { EditorView } from "prosemirror-view";
import {
  computed,
  type ComputedRef,
  type Ref,
  ref,
  shallowRef,
  toRaw,
  watch,
} from "vue";

import { afterCanonicalCompositionSettles } from "@stll/folio-core/controller/canonicalInputTimer";
import { resolveCanonicalReviewRange } from "@stll/folio-core/controller/canonicalReview";
import {
  createControlledComments,
  loadOf,
} from "@stll/folio-core/controller/controlledComments";
import {
  type FolioEditor,
  readInternalFolioEditor,
} from "@stll/folio-core/controller/folioEditor";
import { cloneCommentsWithParagraphPropertySources } from "@stll/folio-core/docx/document-clone";
import {
  type CommentRecords,
  commentRecordsOf,
  editCommentRecords,
  subscribeCommentRecords,
  syncCommentRecords,
} from "@stll/folio-core/prosemirror/commentRecords";
import type { Comment } from "@stll/folio-core/types/content";
import type { Document } from "@stll/folio-core/types/document";

export type UseCommentManagementOptions = {
  editorView: Ref<EditorView | null>;
  getDocument: () => Document | null;
  editor?: FolioEditor;
  author: () => string;
  /** Reader for the controlled `comments` prop (undefined => uncontrolled). */
  commentsProp: () => Comment[] | undefined;
  /** Fires on every comment-list mutation (controlled and uncontrolled). */
  onCommentsChange: (comments: Comment[]) => void;
  /**
   * Whether the comments are a canonical room's: the controlled prop then
   * only reports them and is never read back into the session.
   */
  commentsFromRoom?: () => boolean;
  /** Reactive invalidation for the canonical document reader. */
  canonicalTick?: Ref<number>;
  /** Re-run layout after a mutation that changed marks in the document. */
  reLayout: () => void;
  /** Whether the editor is read-only; user comment edits are then refused. */
  readOnly: () => boolean;
  /** Report a refused edit to the host. */
  onReadOnlyEditAttempt: () => void;
};

export type UseCommentManagementReturn = {
  comments: ComputedRef<Comment[]>;
  /**
   * True when the comment thread list has user mutations not yet serialized by
   * `save()`. Mirrors React's `commentsDirtyRef`: comment edits (add / reply /
   * resolve / unresolve / delete) do not touch the PM document, so they are
   * invisible to the doc-dirty flag; this surfaces them. Set on every user
   * comment mutation, cleared on document load (`seedFromDocument`) and on a
   * successful save (`clearCommentsDirty`).
   */
  commentsDirty: ComputedRef<boolean>;
  /** Clear {@link commentsDirty} after a successful save. */
  clearCommentsDirty: () => void;
  /** Append a comment and emit the change. */
  pushComment: (comment: Comment) => void;
  /** Append a batch of committed comments and emit one change. */
  appendComments: (additions: Comment[]) => void;
  /** Replace the whole list and emit the change (uncontrolled also stores it). */
  setComments: (next: Comment[]) => void;
  /** Seed internal comments from the loaded document. */
  seedFromDocument: () => void;
  handleReply: (parentId: number, text: string) => void;
  handleResolve: (commentId: number) => void;
  handleUnresolve: (commentId: number) => void;
  handleDelete: (commentId: number) => void;
  handleTrackedChangeReply: (revisionId: number, text: string) => void;
  handleAcceptChangeById: (revisionId: number) => void;
  handleRejectChangeById: (revisionId: number) => void;
  handleAcceptChange: (from: number, to: number) => void;
  handleRejectChange: (from: number, to: number) => void;
};

export function useCommentManagement(
  options: UseCommentManagementOptions,
): UseCommentManagementReturn {
  const internalComments = ref<Comment[]>([]);
  // Only edits made after the load count towards a pending save.
  const commentsDirty = ref(false);

  function markCommentsDirty(): void {
    commentsDirty.value = true;
  }

  function clearCommentsDirty(): void {
    commentsDirty.value = false;
  }

  const isControlled = computed(() => options.commentsProp() !== undefined);

  // The body editor's records, when its state holds them (the default
  // session). Uncontrolled, they are the list; a controlled prop stays the
  // list and is written into them, so undo and redo work on the value the
  // host accepted and report what they restore as a request.
  const records = shallowRef<Comment[] | null>(null);
  watch(
    options.editorView,
    (view, _previous, onCleanup) => {
      if (!view) {
        records.value = null;
        return;
      }
      const mirror = (next: CommentRecords | null) => {
        records.value = next === null ? null : [...next];
        return records.value;
      };
      mirror(commentRecordsOf(view.state));
      onCleanup(
        subscribeCommentRecords(view, (next, origin) => {
          const list = mirror(next);
          if (origin === "sync" || list === null) return;
          markCommentsDirty();
          options.onCommentsChange(list);
        }),
      );
    },
    { immediate: true, flush: "sync" },
  );

  // Records that differ from a controlled prop take it: an edit the host did
  // not accept is withdrawn, and a newly loaded document takes it too.
  watch(
    [() => options.commentsProp(), records],
    ([requested, current]) => {
      const view = options.editorView.value;
      if (requested === undefined || current === null || !view) return;
      if (JSON.stringify(current) === JSON.stringify(requested)) return;
      const transaction = syncCommentRecords(view.state, toRaw(requested));
      if (transaction) view.dispatch(transaction);
    },
    { flush: "post", deep: true },
  );

  /** An edit to the records, when the editor holds them. */
  function editRecords(next: Comment[]): boolean {
    const view = options.editorView.value;
    if (!view || commentRecordsOf(view.state) === null) return false;
    const transaction = editCommentRecords(view.state, toRaw(next));
    if (transaction) view.dispatch(transaction);
    return true;
  }
  const canonicalReader = () =>
    readInternalFolioEditor(options.editor) ?? options.editor ?? null;
  const canonicalComments = computed(() => {
    void options.canonicalTick?.value;
    return canonicalReader()?.getCanonicalComments() ?? null;
  });
  const canonicalVersion = computed(() => {
    void options.canonicalTick?.value;
    return canonicalReader()?.getCanonicalCommittedVersion() ?? null;
  });
  const comments = computed<Comment[]>(
    () =>
      canonicalComments.value ??
      (isControlled.value
        ? (options.commentsProp() ?? [])
        : (records.value ?? internalComments.value)),
  );

  const lastCanonicalComments = ref<string | null>(null);
  let reported: { load: string | null; comments: string } | null = null;
  // One load can be both a changed list and the list the host has yet to read.
  // Another load reports its own list, also when it equals the one before.
  const reportComments = (next: Comment[], serialized: string) => {
    const version = canonicalVersion.value;
    const load = version === null ? null : loadOf(version);
    if (reported?.load === load && reported.comments === serialized) return;
    reported = { load, comments: serialized };
    options.onCommentsChange(next);
  };
  watch(
    canonicalComments,
    (next) => {
      if (next === null) {
        lastCanonicalComments.value = null;
        reported = null;
        return;
      }
      const serialized = JSON.stringify(next);
      if (
        lastCanonicalComments.value !== null &&
        lastCanonicalComments.value !== serialized
      ) {
        reportComments(next, serialized);
      }
      lastCanonicalComments.value = serialized;
    },
    { flush: "sync" },
  );

  const controlled = createControlledComments();
  const controlledRetry = ref(0);
  watch(
    [
      canonicalVersion,
      // Serializing reads every nested field, so in-place reactive edits
      // (a resolved flag, changed text) count as a new host value.
      () => {
        const requested = options.commentsProp();
        return requested === undefined ? undefined : JSON.stringify(requested);
      },
      controlledRetry,
    ],
    ([committedVersion, serialized], _previous, onCleanup) => {
      const current = canonicalComments.value;
      if (
        committedVersion === null ||
        current === null ||
        options.commentsFromRoom?.() === true
      ) {
        controlled.reset();
        return;
      }
      if (serialized === undefined) {
        controlled.absent();
        return;
      }
      const document = JSON.stringify(current);
      const step = controlled.next({
        committedVersion,
        current: document,
        requested: serialized,
      });
      if (step.type === "unchanged") return;
      if (step.type === "report") {
        reportComments(current, document);
        return;
      }
      const requested = options.commentsProp() ?? [];
      const result = options.editor?.applyCanonicalComment({
        type: "replace",
        comments: toRaw(requested),
      });
      // Only an applied value is handled; a value deferred by composition retries.
      if (result?.status === "applied") {
        controlled.written(serialized);
        return;
      }
      if (result?.status !== "refused" || result.retry !== "afterComposition")
        return;
      const view = options.editor?.getView();
      if (!view) return;
      onCleanup(
        afterCanonicalCompositionSettles(
          view,
          () => (controlledRetry.value += 1),
        ),
      );
    },
    { flush: "post" },
  );

  function setComments(next: Comment[]): boolean {
    const result = options.editor?.applyCanonicalComment({
      type: "replace",
      comments: toRaw(next),
    });
    if (result !== null && result !== undefined) return true;
    // The records report the edit themselves.
    if (editRecords(next)) return false;
    if (!isControlled.value) internalComments.value = next;
    options.onCommentsChange(next);
    return false;
  }

  function appendComments(additions: Comment[]): void {
    if (additions.length === 0) return;
    if (!setComments([...comments.value, ...additions])) markCommentsDirty();
  }

  function pushComment(comment: Comment): void {
    appendComments([comment]);
  }

  function seedFromDocument(): void {
    // A document load/swap is a clean baseline: the seeded comments came from the
    // just-loaded file, so nothing is pending (mirrors React clearing
    // `commentsDirtyRef` on document reset). Cleared unconditionally so a
    // controlled host's swap resets the flag too.
    clearCommentsDirty();
    if (canonicalComments.value !== null) return;
    if (isControlled.value) return;
    const bodyComments = options.getDocument()?.package.document.comments;
    // The records were loaded with the document. Before the canonical
    // reader is ready, seed only the sidebar fallback. Writing the records
    // back would submit a user edit, which a read-only session refuses.
    const loaded = cloneCommentsWithParagraphPropertySources(
      bodyComments ?? [],
    );
    internalComments.value = loaded;
    options.onCommentsChange(loaded);
  }

  function handleReply(parentId: number, text: string): void {
    const result = options.editor?.applyCanonicalComment({
      type: "create",
      text,
      author: options.author(),
      anchor: { kind: "reply", parentId },
    });
    if (result !== null && result !== undefined) return;
    // Without a canonical session the document is not editable.
    options.onReadOnlyEditAttempt();
  }

  function handleResolve(commentId: number): void {
    const result = options.editor?.applyCanonicalComment({
      type: "resolve",
      id: commentId,
      status: "resolved",
    });
    if (result !== null && result !== undefined) return;
    // Without a canonical session the document is not editable.
    options.onReadOnlyEditAttempt();
  }

  function handleUnresolve(commentId: number): void {
    const result = options.editor?.applyCanonicalComment({
      type: "resolve",
      id: commentId,
      status: "open",
    });
    if (result !== null && result !== undefined) return;
    // Without a canonical session the document is not editable.
    options.onReadOnlyEditAttempt();
  }

  function handleDelete(commentId: number): void {
    const result = options.editor?.applyCanonicalComment({
      type: "delete",
      id: commentId,
    });
    if (result !== null && result !== undefined) return;
    // Without a canonical session the document is not editable.
    options.onReadOnlyEditAttempt();
  }

  function handleTrackedChangeReply(revisionId: number, text: string): void {
    const result = options.editor?.applyCanonicalComment({
      type: "create",
      text,
      author: options.author(),
      anchor: { kind: "revision", story: "main", revisionId },
    });
    if (result !== null && result !== undefined) return;
    // Without a canonical session the document is not editable.
    options.onReadOnlyEditAttempt();
  }

  function resolveChangeById(revisionId: number, accept: boolean): void {
    const view = options.editorView.value;
    if (!view) return;
    if (canonicalComments.value !== null && options.editor) {
      options.editor.resolveCanonicalRevisions(
        [revisionId],
        accept ? "accept" : "reject",
      );
      return;
    }
  }

  function handleAcceptChangeById(revisionId: number): void {
    resolveChangeById(revisionId, true);
  }

  function handleRejectChangeById(revisionId: number): void {
    resolveChangeById(revisionId, false);
  }

  function handleAcceptChange(from: number, to: number): void {
    const view = options.editorView.value;
    if (!view) return;
    resolveCanonicalReviewRange({
      editor: options.editor,
      from,
      to,
      resolution: "accept",
    });
  }

  function handleRejectChange(from: number, to: number): void {
    const view = options.editorView.value;
    if (!view) return;
    resolveCanonicalReviewRange({
      editor: options.editor,
      from,
      to,
      resolution: "reject",
    });
  }

  return {
    comments,
    commentsDirty: computed(() => commentsDirty.value),
    clearCommentsDirty,
    pushComment,
    appendComments,
    setComments,
    seedFromDocument,
    handleReply,
    handleResolve,
    handleUnresolve,
    handleDelete,
    handleTrackedChangeReply,
    handleAcceptChangeById,
    handleRejectChangeById,
    handleAcceptChange,
    handleRejectChange,
  };
}
