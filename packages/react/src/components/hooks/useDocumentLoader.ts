/**
 * useDocumentLoader — thin React binding around DocumentLoaderManager.
 *
 * The manager owns the load-generation counter and the parse → reset → history
 * → fonts orchestration; this hook keeps the React glue: the prop-change
 * effects that drive a load, the original buffer ref, and re-binding the host
 * callbacks each render.
 */

import {
  useEffect,
  useEffectEvent,
  useLayoutEffect,
  useRef,
  useState,
} from "react";

import type { DocxCompatibility } from "@stll/folio-core/docx/compatibility";
import { DocumentLoaderManager } from "@stll/folio-core/managers/DocumentLoaderManager";
import type {
  DocumentLoadState,
  DocumentSource,
} from "@stll/folio-core/managers/DocumentLoaderManager";
import type { Document } from "@stll/folio-core/types/document";
import type { ReadonlyDocument } from "@stll/folio-core/types/documentModel";
import { getDocumentLoadSource } from "@stll/folio-core/utils/documentLoaderBehavior";
import type { DocumentLoadSource } from "@stll/folio-core/utils/documentLoaderBehavior";
import type { DocxInput } from "@stll/folio-core/utils/docxInput";

import type { UseHistoryReturn } from "../../hooks/useHistory";

export type {
  DocumentLoadState,
  DocumentSource,
} from "@stll/folio-core/managers/DocumentLoaderManager";

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

type UseDocumentLoaderParams = {
  /** Raw DOCX input (ArrayBuffer, Uint8Array, Blob, or File). */
  documentBuffer: DocxInput | null | undefined;
  /** Pre-parsed document (alternative to documentBuffer). */
  initialDocument: Document | null | undefined;
  /** Password for Agile-encrypted .docx files (Office 2010+). */
  password?: string | undefined;
  requestPassword?:
    import("@stll/folio-core/docx/passwordLoad").RequestPassword | undefined;
  clearPrompt: () => void;
  /** History instance — used to reset/push document state. */
  history: UseHistoryReturn<ReadonlyDocument | null>;
  /** Called when an unrecoverable parse error occurs. */
  onError: ((error: Error) => void) | undefined;
  /** Called after parsing to report whether editing can preserve fidelity. */
  onCompatibilityChange:
    ((compatibility: DocxCompatibility) => void) | undefined;
  /** Called when a load lands over a document, which can still be read. */
  onLeaveDocument: (source: DocumentSource) => void;
  /**
   * Callback invoked at the start of every load to let the host component
   * clear UI state that is coupled to the previous document (comments,
   * tracked-change sidebar, find-replace matches, etc.).
   */
  onReset: () => void;
  /** Set the document loading slice of EditorState. */
  setDocumentLoadState: (state: DocumentLoadState) => void;
  /** Whether a hidden editor, shown again, opens the host's source again. */
  isReopenedWhenShown: boolean;
};

type UseDocumentLoaderReturn = {
  /** Parse and load a raw DOCX buffer. */
  loadBuffer: (
    buffer: DocxInput,
    options?: { password?: string | undefined },
  ) => Promise<void>;
  /** Load a pre-parsed Document. */
  loadParsedDocument: (doc: Document) => void;
  /** What the shown document was opened from; null before the first. */
  openedSource: () => DocumentSource | null;
  /** The notes the loaded document held without a reference, which a save keeps. */
  heldUnreferencedNotes: () => ReadonlySet<string>;
  /** Reset internal + UI state for a fresh document. */
  resetForNewDocument: () => void;
  /** Ref holding the original ArrayBuffer for selective save / repack. */
  originalBufferRef: React.RefObject<ArrayBuffer | null>;
  /**
   * Identity of the document currently in history: fresh per load, stable
   * across internal edits, `"0"` until the first load lands. Hand it to the
   * paged editor as its `documentIdentity` so the hidden editor resets exactly
   * when a load commits (same render as the new history state), never for the
   * loaded document round-tripping back through state.
   */
  loadedDocumentIdentity: string;
  manager: DocumentLoaderManager;
};

// ---------------------------------------------------------------------------
// Hook
// ---------------------------------------------------------------------------

export const useDocumentLoader = ({
  documentBuffer,
  initialDocument,
  password,
  requestPassword,
  clearPrompt,
  history,
  onError,
  onCompatibilityChange,
  onLeaveDocument,
  onReset,
  setDocumentLoadState,
  isReopenedWhenShown,
}: UseDocumentLoaderParams): UseDocumentLoaderReturn => {
  /** Original DOCX buffer kept for selective save / full repack. */
  const originalBufferRef = useRef<ArrayBuffer | null>(null);
  const originalBufferIdentityRef = useRef<string | null>(null);
  const [loadedDocumentIdentity, setLoadedDocumentIdentity] = useState("0");

  // The manager instance is stable; its bound methods are created once so the
  // returned references stay referentially stable across renders.
  const [{ manager, api }] = useState(() => {
    const instance = new DocumentLoaderManager({
      history,
      onError,
      onCompatibilityChange,
      onLeaveDocument,
      onReset,
      setDocumentLoadState,
      setLoadedDocumentIdentity,
    });
    return {
      manager: instance,
      api: {
        loadBuffer: instance.loadBuffer.bind(instance),
        loadParsedDocument: instance.loadParsedDocument.bind(instance),
        openedSource: instance.openedSource.bind(instance),
        heldUnreferencedNotes: instance.heldUnreferencedNotes.bind(instance),
        resetForNewDocument: instance.resetForNewDocument.bind(instance),
      },
    };
  });

  // Re-bind host callbacks so the manager always sees the latest closures.
  useLayoutEffect(() => {
    manager.setCallbacks({
      requestPassword,
      history,
      onError,
      onCompatibilityChange,
      onLeaveDocument,
      onReset,
      setDocumentLoadState,
      setLoadedDocumentIdentity,
    });
  }, [
    manager,
    requestPassword,
    history,
    onError,
    onCompatibilityChange,
    onLeaveDocument,
    onReset,
    setDocumentLoadState,
  ]);

  const loadCommittedSource = useEffectEvent(
    (source: Exclude<DocumentLoadSource, { type: "none" }>) => {
      manager.setCallbacks({
        requestPassword,
        history,
        onError,
        onCompatibilityChange,
        onLeaveDocument,
        onReset,
        setDocumentLoadState,
        setLoadedDocumentIdentity,
      });
      clearPrompt();
      if (source.type === "parsed-document") {
        api.loadParsedDocument(source.document);
        return;
      }

      void api.loadBuffer(source.buffer, { password });
    },
  );
  // Only the source taken away stops opening: a load through the ref is the
  // host's own, and may have started before this effect.
  const withdrawSource = useEffectEvent((source: DocumentLoadSource) => {
    if (source.type === "none") return;
    const withdrawn =
      source.type === "buffer" ? source.buffer : source.document;
    if (manager.withdrawSource(withdrawn)) clearPrompt();
  });
  const resumeLoad = useEffectEvent(() => {
    const isResumed = manager.resumeLoad({ password });
    if (isResumed) clearPrompt();
    return isResumed;
  });
  // An editor hidden and shown again runs this effect again for the document
  // it already shows, whose edits another load would drop.
  const isReopened = useEffectEvent(() => isReopenedWhenShown);
  const committedSourceRef = useRef<Pick<
    UseDocumentLoaderParams,
    "documentBuffer" | "initialDocument"
  > | null>(null);
  useEffect(() => {
    const committed = committedSourceRef.current;
    const isResumed = resumeLoad();
    if (
      committed !== null &&
      (isResumed || !isReopened()) &&
      committed.documentBuffer === documentBuffer &&
      committed.initialDocument === initialDocument
    )
      return;
    committedSourceRef.current = { documentBuffer, initialDocument };
    const source = getDocumentLoadSource({ documentBuffer, initialDocument });
    if (source.type !== "none") loadCommittedSource(source);
    else if (committed !== null)
      withdrawSource(getDocumentLoadSource(committed));
  }, [documentBuffer, initialDocument]);
  // Hiding the editor and unmounting it both end here; shown again, the
  // effect above goes on with whichever load was running.
  useEffect(() => () => manager.interruptLoad(), [manager]);

  const clearPromptOnPasswordRetry = useEffectEvent(clearPrompt);
  // A simultaneous source change starts its own load before this retry.
  useEffect(() => {
    if (password === undefined) return;
    const { update, waiting } = manager.passwords;
    if (update) update(password);
    else if (waiting) {
      clearPromptOnPasswordRetry();
      void manager.loadBuffer(waiting, { password });
    }
  }, [manager, password]);

  // A saved baseline belongs to this load; internal edits must not replace it.
  useEffect(() => {
    if (originalBufferIdentityRef.current === loadedDocumentIdentity) return;
    originalBufferIdentityRef.current = loadedDocumentIdentity;
    if (history.state?.originalBuffer) {
      originalBufferRef.current = history.state.originalBuffer;
      return;
    }
    originalBufferRef.current =
      documentBuffer instanceof ArrayBuffer ? documentBuffer : null;
  }, [history.state, documentBuffer, loadedDocumentIdentity]);

  return {
    loadBuffer: api.loadBuffer,
    manager,
    loadParsedDocument: api.loadParsedDocument,
    openedSource: api.openedSource,
    heldUnreferencedNotes: api.heldUnreferencedNotes,
    resetForNewDocument: api.resetForNewDocument,
    originalBufferRef,
    loadedDocumentIdentity,
  };
};
