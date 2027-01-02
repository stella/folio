import {
  CANONICAL_DOCX_PARSE_OPTIONS,
  holdsUniqueSeedIds,
  prepareCanonicalDocumentInput,
} from "../docx/canonicalSessionInput";
import { inspectDocxCompatibility } from "../docx/compatibility";
import type { DocxCompatibility } from "../docx/compatibility";
import { DocxEncryptionError } from "../docx/encryption/errors";
import { PasswordLoad, type RequestPassword } from "../docx/passwordLoad";
/**
 * DocumentLoaderManager
 *
 * Framework-agnostic DOCX load/state orchestration, extracted from the React
 * `useDocumentLoader` hook. Owns the monotonic load-generation counter that
 * discards stale async loads and runs the parse → reset → history → fonts
 * sequence. The pure load-source resolution lives in `documentLoaderBehavior`.
 *
 * The adapter keeps only React concerns: the prop-change effects, the original
 * buffer ref, and the host callbacks (which it re-binds via `setCallbacks`).
 */
import { recordDocumentLoadPhase } from "../layout-engine/layoutInstrumentation";
import { heldUnreferencedNotes } from "../prosemirror/noteReferenceReview";
import type { Document } from "../types/document";
import type { ReadonlyDocument } from "../types/documentModel";
import { resetAuthorColors } from "../utils/authorColors";
import type { DocxInput } from "../utils/docxInput";
import { loadFontsWithMapping } from "../utils/fontLoader";

export type DocumentLoadState =
  | { status: "loading" }
  | { status: "ready" }
  | { status: "error"; message: string };

/**
 * Minimal structural view of the editor history the loader drives. Declared
 * here so core does not depend on the React `useHistory` return type.
 */
export type DocumentLoaderHistory = {
  /** The current document model, or null before any load. */
  readonly state: ReadonlyDocument | null;
  /** Reset history to a freshly loaded document. */
  reset: (document: Document) => void;
};

/** What a host gave the editor to open. */
export type DocumentSource = DocxInput | Document;

type DocumentLoad = { generation: number; source: DocumentSource };

export type DocumentLoaderCallbacks = {
  /** Editor history to reset/seed with the loaded document. */
  history: DocumentLoaderHistory;
  requestPassword?: RequestPassword | undefined;
  /**
   * Receives the identity of the document that just landed in history. Every
   * load allocates a fresh identity, so the adapter can tell an external load
   * (a new file, or the same file re-parsed) from the loaded document being
   * round-tripped back through its own state after an internal edit.
   */
  setLoadedDocumentIdentity: (identity: string) => void;
  /** Called when an unrecoverable parse error occurs. */
  onError: ((error: Error) => void) | undefined;
  /** Called after parsing to report whether editing can preserve fidelity. */
  onCompatibilityChange:
    ((compatibility: DocxCompatibility) => void) | undefined;
  /**
   * Called when a load lands over a document, which can still be read, with
   * what that one was opened from.
   */
  onLeaveDocument: (source: DocumentSource) => void;
  /** Clears UI state coupled to the previous document at the start of a load. */
  onReset: () => void;
  /** Sets the document loading slice of editor state. */
  setDocumentLoadState: (state: DocumentLoadState) => void;
};

export class DocumentLoaderManager {
  private loadGeneration = 0;
  readonly passwords = new PasswordLoad();
  private source: DocumentSource | null = null;
  /**
   * The load asked for last. An encrypted file that did not open stays
   * "unopened": a password may still open it.
   */
  private lastLoad: {
    source: DocumentSource;
    status: "unopened" | "settled";
  } | null = null;
  private interrupted: DocxInput | undefined;
  private callbacks: DocumentLoaderCallbacks;
  private heldNotes: ReadonlySet<string> = new Set();

  constructor(callbacks: DocumentLoaderCallbacks) {
    this.callbacks = callbacks;
  }

  /** Re-bind the host callbacks (the adapter refreshes these every render). */
  setCallbacks(callbacks: DocumentLoaderCallbacks): void {
    this.callbacks = callbacks;
  }

  /** What the shown document was opened from; null before the first. */
  openedSource(): DocumentSource | null {
    return this.source;
  }

  private startLoad(source: DocumentSource): number {
    this.lastLoad = { source, status: "unopened" };
    this.interrupted = undefined;
    return ++this.loadGeneration;
  }

  private settleLoad(): void {
    if (this.lastLoad) this.lastLoad.status = "settled";
  }

  /**
   * Cancel the load of a source its host has withdrawn. A load of another
   * source, asked for since, goes on. Returns whether the withdrawn source
   * was the last one asked for.
   */
  withdrawSource(source: DocumentSource): boolean {
    if (this.lastLoad?.source !== source) return false;
    this.passwords.cancel();
    this.loadGeneration += 1;
    if (this.lastLoad.status === "settled") return true;
    this.settleLoad();
    const { history, setDocumentLoadState } = this.callbacks;
    if (history.state === null) setDocumentLoadState({ status: "ready" });
    return true;
  }

  /** Stop opening a buffer until `resumeLoad`, unless another load starts. */
  interruptLoad(): void {
    this.interrupted = this.passwords.cancel();
  }

  /** Open the interrupted buffer again; false when there is none. */
  resumeLoad(options: { password?: string | undefined }): boolean {
    if (this.interrupted === undefined) return false;
    void this.loadBuffer(this.interrupted, options);
    return true;
  }

  /** Reset color/UI state coupled to the previous document. */
  resetForNewDocument(): void {
    resetAuthorColors();
    this.callbacks.onReset();
  }

  /**
   * Load an already-parsed document. Allocates a load generation like
   * `loadBuffer`, so a buffer parse still in flight when this lands is
   * discarded instead of overwriting the newer document. A canonical session
   * opens a model whose paragraphs lack unique ids once
   * `prepareCanonicalDocumentInput` has established them; any other model
   * lands at once.
   */
  loadParsedDocument(doc: Document): void {
    // Throws on a malformed model, before it could supersede a running load.
    const isReady = holdsUniqueSeedIds(doc);
    this.passwords.cancel();
    const generation = this.startLoad(doc);
    if (isReady) {
      this.commitParsedDocument(doc, { generation, source: doc });
      return;
    }
    void this.loadCanonicalDocument(doc, { generation, source: doc });
  }

  private async loadCanonicalDocument(
    doc: Document,
    load: DocumentLoad,
  ): Promise<void> {
    const { history, onError, setDocumentLoadState } = this.callbacks;
    if (history.state === null) setDocumentLoadState({ status: "loading" });
    const prepared = await prepareCanonicalDocumentInput(doc);
    if (this.loadGeneration !== load.generation) return;
    if (prepared.isErr()) {
      this.settleLoad();
      setDocumentLoadState({
        status: "error",
        message: prepared.error.message,
      });
      onError?.(prepared.error);
      return;
    }
    this.commitParsedDocument(prepared.value, load);
  }

  /**
   * The notes the loaded document held without a reference: its content,
   * which a save keeps (see `withoutUnreferencedNotes`).
   */
  heldUnreferencedNotes(): ReadonlySet<string> {
    return this.heldNotes;
  }

  private commitParsedDocument(
    doc: Document,
    { generation, source }: DocumentLoad,
  ): void {
    if (this.source !== null) this.callbacks.onLeaveDocument(this.source);
    // The host may have opened yet another document from there.
    if (this.loadGeneration !== generation) return;
    this.source = source;
    this.settleLoad();
    const {
      history,
      onCompatibilityChange,
      setDocumentLoadState,
      setLoadedDocumentIdentity,
    } = this.callbacks;
    this.resetForNewDocument();
    this.heldNotes = heldUnreferencedNotes(doc);
    history.reset(doc);
    setLoadedDocumentIdentity(String(generation));
    onCompatibilityChange?.(inspectDocxCompatibility(doc));
    setDocumentLoadState({ status: "ready" });
    // Defer font loading so the first page renders immediately.
    if (doc.requiredFonts && doc.requiredFonts.length > 0) {
      loadFontsWithMapping(doc.requiredFonts).catch(() => undefined);
    }
  }

  /**
   * Parse and load a raw DOCX buffer. A monotonic generation counter discards
   * the result (and any error) when a newer load started while this one was in
   * flight.
   */
  async loadBuffer(
    buffer: DocxInput,
    options: { password?: string | undefined } = {},
  ): Promise<void> {
    const { history, onError, setDocumentLoadState } = this.callbacks;
    const generation = this.startLoad(buffer);
    const hasLoadedDocument = history.state !== null;
    if (!hasLoadedDocument) {
      setDocumentLoadState({ status: "loading" });
    }

    try {
      // Skip blocking font preload during parsing; fonts load asynchronously
      // in loadParsedDocument after the first render.
      const parseStartedAt = performance.now();
      let doc: Document;
      try {
        const parseOptions = {
          ...CANONICAL_DOCX_PARSE_OPTIONS,
          password: options.password,
          requestPassword: this.callbacks.requestPassword,
        };
        // The loader keeps the document to itself until the editor seeds it.
        const opened = await this.passwords.open(buffer, parseOptions);
        if (!opened) {
          if (generation !== this.loadGeneration) return;
          this.settleLoad();
          if (!history.state) setDocumentLoadState({ status: "ready" });
          return;
        }
        if (opened.isErr()) throw opened.error;
        doc = opened.value.document;
      } finally {
        recordDocumentLoadPhase(
          "docx-parse",
          performance.now() - parseStartedAt,
        );
      }
      if (this.loadGeneration !== generation) {
        return;
      }
      this.commitParsedDocument(doc, { generation, source: buffer });
    } catch (error) {
      if (this.loadGeneration !== generation) {
        return;
      }
      const message =
        error instanceof Error ? error.message : "Failed to parse document";
      const isEncrypted = error instanceof DocxEncryptionError;
      if (!isEncrypted) this.settleLoad();
      if (!isEncrypted || !history.state)
        setDocumentLoadState({ status: "error", message });
      onError?.(error instanceof Error ? error : new Error(message));
    }
  }
}
