/**
 * Default-ensure view policy for imperative editor refs (`DocxEditorRef`,
 * `PagedEditorRef`, `FolioEditor`).
 *
 * Every method — and every method on a nested API object such as
 * `autocomplete` — synchronously ensures the hidden EditorView exists when a
 * document is loaded, unless its key is in the explicit `noViewKeys` allowlist.
 * Adding a new method to any ref type is therefore safe by default.
 */

const EMPTY_NO_VIEW_KEYS: ReadonlySet<string> = new Set();

export const PAGED_EDITOR_REF_NO_VIEW_KEYS: ReadonlySet<string> = new Set([
  "getEditor",
  "ensureView",
  "getLayout",
  "scrollToPage",
  "getScrollRoot",
  "onLayoutChange",
  "blur",
  "isFocused",
  "closeNoteStory",
  "readDocumentModel",
  "preparePrint",
]);

export const DOCX_EDITOR_REF_NO_VIEW_KEYS: ReadonlySet<string> = new Set([
  "loadDocument",
  "loadDocumentBuffer",
  "ensureEditorView",
  "getEditorRef",
  "getEditor",
  "getScrollRoot",
  "onLayoutChange",
  "getCurrentPage",
  "getTotalPages",
  "scrollToPage",
  "setZoom",
  "getZoom",
  "getReadOnlyReason",
  "hasPendingChanges",
  "setCommentsPanelOpen",
  "preparePrint",
  "getReviewState",
]);

export const FOLIO_EDITOR_NO_VIEW_KEYS: ReadonlySet<string> = new Set([
  "loadDocument",
  "loadDocx",
  "ensureView",
  "ensureViewIfLoaded",
  "isViewRequested",
  "getLayout",
  "on",
  "off",
  "hasCanonicalPendingChanges",
]);

export const bindRefWithViewPolicy = <T extends object>(
  raw: T,
  noViewKeys: ReadonlySet<string>,
  ensureView: () => void,
): T => {
  const boundObjects = new WeakMap<object, object>();
  return new Proxy(raw, {
    get(target, prop, receiver) {
      const value: unknown = Reflect.get(target, prop, receiver);
      if (typeof prop !== "string" || noViewKeys.has(prop)) {
        return value;
      }
      if (typeof value === "function") {
        return (...args: unknown[]): unknown => {
          ensureView();
          const result: unknown = Reflect.apply(value, target, args);
          return result;
        };
      }
      if (typeof value === "object" && value !== null) {
        const cached = boundObjects.get(value);
        if (cached !== undefined) {
          return cached;
        }
        const wrapped = bindRefWithViewPolicy(
          value,
          EMPTY_NO_VIEW_KEYS,
          ensureView,
        );
        boundObjects.set(value, wrapped);
        return wrapped;
      }
      return value;
    },
  });
};
