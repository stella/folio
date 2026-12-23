import { EditorState } from "prosemirror-state";
/**
 * Framework-neutral lifecycle owner for persistent header/footer EditorViews.
 *
 * Each distinct relationship id owns one off-screen ProseMirror view. Painted
 * header/footer instances that share that relationship therefore share live
 * editor state, and adapters only decide when to synchronize or destroy the
 * manager.
 */
import { type DirectEditorProps, EditorView } from "prosemirror-view";

import { type HeaderFooterStory, OP_STORIES } from "@stll/docx-core/ops";

import { CanonicalSessionError } from "../canonical/canonicalSession";
import { documentEditOf } from "../prosemirror/documentEdit";
import {
  createNativeNavigationPlugin,
  createNativeSelectionRefreshPlugin,
} from "../prosemirror/nativeSelection";
import { createDocumentNumberingPlugin } from "../prosemirror/plugins/documentNumbering";
import { createDocumentStyleContextPlugin } from "../prosemirror/plugins/documentStyles";
import { registerViewOwners } from "../prosemirror/viewOwners";
import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type {
  Document,
  HeaderFooter,
  StyleDefinitions,
} from "../types/document";
import {
  type DeepReadonly,
  readModel,
  type ReadonlyDocument,
} from "../types/documentModel";
import { refuseGatedEdit } from "./canonicalSessionRefusalError";
import {
  createCanonicalStoryEditor,
  refreshCanonicalStoryView,
  syncStoryViewEditable,
} from "./canonicalStoryEditor";
import type { HiddenEditorApi } from "./hiddenEditorApi";

export type HeaderFooterPartKind = HeaderFooterStory["kind"];

export type HeaderFooterPartKey = HeaderFooterStory;

export type HeaderFooterEditorTransaction = {
  docChanged: boolean;
  kind: HeaderFooterPartKind;
  rId: string;
  selectionChanged: boolean;
  view: EditorView;
};

export type HeaderFooterEditorManagerDeps = {
  createView?:
    | ((mountNode: HTMLElement, props: DirectEditorProps) => EditorView)
    | undefined;
  getReadOnly?: (() => boolean) | undefined;
  getCanonicalApi?: (() => HiddenEditorApi | null) | undefined;
  /**
   * The canonical session's own document, read without a copy (see
   * `HiddenEditorManager.readCanonicalDocument`); null outside a session.
   */
  readCanonicalDocument: () => ReadonlyDocument | null;
  onSessionRefusal?:
    | ((reason: string, ground: CanonicalRefusalGround, error?: Error) => void)
    | undefined;
  getHost: () => HTMLElement | null;
  getStyles: () => DeepReadonly<StyleDefinitions> | null | undefined;
  onTransaction?:
    ((transaction: HeaderFooterEditorTransaction) => void) | undefined;
};

const createEditorView = (
  mountNode: HTMLElement,
  props: DirectEditorProps,
): EditorView => new EditorView(mountNode, props);

export type PageField = "PAGE" | "NUMPAGES";

export type HeaderFooterEditorManager = {
  insertPageField: (rId: string, field: PageField) => boolean;
  destroy: () => void;
  getView: (rId: string) => EditorView | null;
  listSlots: () => HeaderFooterPartKey[];
  /**
   * The session's document with every story's edits. It is read-only: a
   * writer copies it first (`cloneDocumentWithParagraphPropertySources`).
   */
  snapshotDocument: () => ReadonlyDocument;
  sync: () => void;
};

export const enumerateHeaderFooterParts = ({
  headers,
  footers,
}: {
  headers: Map<string, HeaderFooter> | undefined;
  footers: Map<string, HeaderFooter> | undefined;
}): HeaderFooterPartKey[] => {
  const parts: HeaderFooterPartKey[] = [];
  if (headers) {
    for (const rId of headers.keys()) {
      parts.push({ kind: "header", rId });
    }
  }
  if (footers) {
    for (const rId of footers.keys()) {
      if (!headers?.has(rId)) {
        parts.push({ kind: "footer", rId });
      }
    }
  }
  return parts;
};

export const enumerateDocumentHeaderFooterParts = (
  document: Document | null,
): HeaderFooterPartKey[] => {
  if (!document?.package) {
    return [];
  }
  return enumerateHeaderFooterParts({
    headers: document.package.headers,
    footers: document.package.footers,
  });
};

const resolveHeaderFooter = (
  document: Document | null,
  { kind, rId }: HeaderFooterPartKey,
): HeaderFooter | null => {
  const parts =
    kind === "header" ? document?.package.headers : document?.package.footers;
  return parts?.get(rId) ?? null;
};

type MountedView = {
  kind: HeaderFooterPartKind;
  mountNode: HTMLElement;
  rId: string;
  view: EditorView;
  releaseOwners: () => void;
};

export const createHeaderFooterEditorManager = (
  deps: HeaderFooterEditorManagerDeps,
): HeaderFooterEditorManager => {
  const mounted = new Map<string, MountedView>();

  const destroyMounted = (part: MountedView): void => {
    part.releaseOwners();
    part.view.destroy();
    part.mountNode.remove();
  };

  const destroy = (): void => {
    for (const part of mounted.values()) {
      destroyMounted(part);
    }
    mounted.clear();
  };

  const sync = (): void => {
    const host = deps.getHost();
    if (!host) {
      return;
    }

    const { getReadOnly } = deps;
    if (getReadOnly)
      for (const part of mounted.values())
        syncStoryViewEditable(part.view, getReadOnly);

    const canonicalApi = deps.getCanonicalApi?.();
    if (!canonicalApi?.isViewRequested()) {
      destroy();
      return;
    }

    // Pending IME input owns its view until the shared session commits.
    if (canonicalApi.isCanonicalComposing()) return;

    if (!canonicalApi.getCanonicalStoryProjection(OP_STORIES.MAIN)) {
      destroy();
      return;
    }

    const owned = deps.readCanonicalDocument();
    const document = owned && readModel(owned);
    const styles = deps.getStyles();
    const numbering = document?.package.numbering;
    const wanted = new Map(
      enumerateDocumentHeaderFooterParts(document).map(
        (part) => [part.rId, part] as const,
      ),
    );

    for (const [rId, part] of mounted) {
      if (wanted.has(rId)) {
        continue;
      }
      destroyMounted(part);
      mounted.delete(rId);
    }

    for (const part of wanted.values()) {
      if (!resolveHeaderFooter(document, part)) {
        continue;
      }

      const existing = mounted.get(part.rId);
      if (existing) {
        if (existing.mountNode.parentElement !== host) {
          host.append(existing.mountNode);
        }
        refreshCanonicalStoryView({
          view: existing.view,
          story: { kind: part.kind, rId: part.rId },
          api: deps.getCanonicalApi?.(),
        });
        continue;
      }

      const canonical = createCanonicalStoryEditor({
        story: { kind: part.kind, rId: part.rId },
        getView: () => view,
        getApi: () => deps.getCanonicalApi?.() ?? null,
        onRefusal: deps.onSessionRefusal,
        onSelectionChange: () =>
          deps.onTransaction?.({
            kind: part.kind,
            rId: part.rId,
            view,
            docChanged: false,
            selectionChanged: true,
          }),
      });
      const canonicalProjection = deps
        .getCanonicalApi?.()
        ?.getCanonicalStoryProjection({ kind: part.kind, rId: part.rId });
      if (!canonicalProjection) continue;

      const mountNode = host.ownerDocument.createElement("div");
      mountNode.dataset["hfRId"] = part.rId;
      mountNode.dataset["hfKind"] = part.kind;
      host.append(mountNode);
      const view = (deps.createView ?? createEditorView)(mountNode, {
        ...canonical.props,
        editable: () => !(deps.getReadOnly?.() ?? false),
        state: EditorState.create({
          doc: canonicalProjection,
          plugins: [
            createDocumentNumberingPlugin(numbering),
            createDocumentStyleContextPlugin(styles),
            createNativeSelectionRefreshPlugin(),
            createNativeNavigationPlugin(),
          ],
        }),
        dispatchTransaction(transaction) {
          if ((deps.getReadOnly?.() ?? false) && transaction.docChanged) {
            // The view is not editable, so only an edit made outside the
            // session's operations reaches here.
            const request = documentEditOf(transaction);
            if (request !== undefined)
              refuseGatedEdit({
                transaction,
                edit: request.edit,
                ground: { condition: CANONICAL_CONDITION.notEditable },
                report: deps.onSessionRefusal,
              });
            return;
          }
          canonical.dispatch(transaction);
        },
      });

      mounted.set(part.rId, {
        kind: part.kind,
        mountNode,
        rId: part.rId,
        view,
        releaseOwners: registerViewOwners(view, canonical.owners),
      });
    }
  };

  return {
    destroy,
    getView: (rId) => mounted.get(rId)?.view ?? null,
    insertPageField: (rId, field) => {
      const part = mounted.get(rId);
      const api = deps.getCanonicalApi?.();
      if (!part || !api || deps.getReadOnly?.()) return false;
      const inserted = api.insertField(
        { instruction: ` ${field} \\* MERGEFORMAT `, displayText: "1" },
        { view: part.view, story: { kind: part.kind, rId } },
      );
      if (inserted) part.view.focus();
      return inserted;
    },
    listSlots: () =>
      [...mounted.values()].map(({ kind, rId }) => ({
        kind,
        rId,
      })),
    snapshotDocument: () => {
      const canonical = deps.getCanonicalApi?.()?.getCanonicalDocument();
      if (canonical) return canonical;
      throw new CanonicalSessionError({
        ground: { condition: CANONICAL_CONDITION.notReady },
        reason: "refused",
        message: "Canonical story snapshot is unavailable.",
      });
    },
    sync,
  };
};
