import type { BoundControlChanges } from "../internal/boundControlChanges";
import type { Document } from "./document";

/** Committed model and conservative changes relative to its parsed source package. */
export type CanonicalSaveSnapshot = {
  document: Document;
  version: number;
  changedBlockIds: readonly string[];
  structure: "stable" | "changed";
  /**
   * The notes the opened package held without a reference. They are its
   * content and survive the save; only a note an edit left without one goes.
   */
  heldUnreferencedNotes: ReadonlySet<string>;
  /**
   * Note paragraphs `touched` since the save baseline (or since the session
   * opened, without one), and those whose content differs from the opened
   * document. A note part is written against the opened package, so a note
   * an edit and its undo left as it was is written as the source held it.
   */
  noteParagraphs: {
    touched: readonly string[];
    changedSinceSource: readonly string[];
  };
  /**
   * Paragraphs touched since the session opened whose content is again what
   * the opened document held. A save against the opened package writes them
   * as the source held them.
   */
  restoredSinceSource: readonly string[];
  /**
   * The headers and footers a section of the opened package referenced. One
   * no section references any more goes; the others survive the save.
   */
  referencedHeaderFootersAtOpen: ReadonlySet<string>;
  /**
   * The session's headers and footers as it read them from the package this
   * save is written against. A part whose model is still the one read is
   * written as that package holds it.
   */
  headerFootersAsRead: CanonicalSaveHeaderFooters;
  /** What the session changed in controls bound to a store, if anything. */
  boundControls?: BoundControlChanges;
  /**
   * The package the session last saved, when it is the one this save
   * patches instead of the opened package.
   */
  saveBaseline?: CanonicalSaveSnapshotBaseline;
};

/** A package's headers and footers, each by relationship id. */
export type CanonicalSaveHeaderFooters = {
  readonly [Kind in "headers" | "footers"]: Document["package"][Kind];
};

/** A saved package's buffer and source captures, without its model. */
export type CanonicalSaveSnapshotBaseline = {
  buffer: ArrayBuffer;
  document: Document;
};
