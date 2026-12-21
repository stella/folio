/**
 * Insert Operations
 *
 * View-level helpers that run the editor's structural insert commands against a
 * live `EditorView`. They are thin ergonomic wrappers over the registered
 * ProseMirror commands (`insertTable`, `insertPageBreak`, `generateTOC`) and the
 * image-from-file command, so a consumer wiring toolbar handlers does not have
 * to know each command's calling convention (factory vs. plain `Command`).
 */

import type { EditorView } from "prosemirror-view";

import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import { DOCUMENT_EDIT_KIND } from "../types/documentEditKind";
import {
  generateTableOfContents,
  insertPageBreak,
  insertTable,
} from "./commands";
import type { GenerateTableOfContentsOptions } from "./commands";
import {
  ImageFileError,
  type ImageFileOutcome,
  insertImageFromFile,
} from "./commands/image";
import {
  type DocumentEditOutcome,
  executeDocumentEdit,
  refuseDocumentEdit,
} from "./documentEdit";
import {
  executeEditorCommand,
  hasEditorCommandOwner,
} from "./executeEditorCommand";

export { ImageFileError, type ImageFileOutcome, insertImageFromFile };

/** Insert a `rows × columns` table at the current selection. */
export function insertTableInView(
  view: EditorView,
  rows: number,
  columns: number,
): boolean {
  return executeEditorCommand(view, insertTable(rows, columns));
}

/** Insert a page break at the current selection. */
export function insertPageBreakInView(view: EditorView): boolean {
  return executeEditorCommand(view, insertPageBreak);
}

/**
 * Generate (or refresh) a table of contents from the document's headings.
 * Only a folio editor's body view can: its session names each heading's
 * bookmark from the document's ids. Any other view is refused.
 *
 * `title` is the caller's because this layer has no locale — see
 * {@link GenerateTableOfContentsOptions}. An editor whose session has not
 * opened yet refuses it.
 */
export function insertTableOfContentsInView(
  view: EditorView,
  options: GenerateTableOfContentsOptions,
): DocumentEditOutcome {
  if (!hasEditorCommandOwner(view))
    return refuseDocumentEdit(view, DOCUMENT_EDIT_KIND.tableOfContents, {
      condition: CANONICAL_CONDITION.notReady,
    });
  return executeDocumentEdit(
    view,
    DOCUMENT_EDIT_KIND.tableOfContents,
    generateTableOfContents(options),
  );
}
