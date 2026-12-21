/**
 * The edits made outside a canonical session's operations, and the catalog
 * notice that names each for the user. Plain data: the editor's gate and its
 * owner live in `prosemirror/documentEdit`.
 */
/** What an edit made outside the session's operations does to the document. */
export const DOCUMENT_EDIT_KIND: {
  readonly insertSymbol: "insertSymbol";
  readonly insertPicture: "insertPicture";
  readonly replacePicture: "replacePicture";
  readonly pictureLayout: "pictureLayout";
  readonly pictureProperties: "pictureProperties";
  readonly contentControl: "contentControl";
  readonly suggestions: "suggestions";
  readonly plainTextPaste: "plainTextPaste";
  readonly hyperlink: "hyperlink";
  readonly hostTransaction: "hostTransaction";
} = {
  insertSymbol: "insertSymbol",
  insertPicture: "insertPicture",
  replacePicture: "replacePicture",
  /** Size, rotation, flip, wrapping, position or place of a picture. */
  pictureLayout: "pictureLayout",
  /** Alternative text or border of a picture. */
  pictureProperties: "pictureProperties",
  contentControl: "contentControl",
  suggestions: "suggestions",
  plainTextPaste: "plainTextPaste",
  hyperlink: "hyperlink",
  /** A transaction a host dispatched through the editor's ref. */
  hostTransaction: "hostTransaction",
} as const;

export type DocumentEditKind =
  (typeof DOCUMENT_EDIT_KIND)[keyof typeof DOCUMENT_EDIT_KIND];

/**
 * The catalog notice that names a refused edit for the user. A host's own
 * transaction names no edit the user made, and reads the general notice.
 */
export const DOCUMENT_EDIT_NOTICE_KEY: {
  readonly insertSymbol: "editor.editRefused.insertSymbol";
  readonly insertPicture: "editor.editRefused.insertPicture";
  readonly replacePicture: "editor.editRefused.replacePicture";
  readonly pictureLayout: "editor.editRefused.pictureChange";
  readonly pictureProperties: "editor.editRefused.pictureChange";
  readonly contentControl: "editor.editRefused.contentControl";
  readonly suggestions: "editor.editRefused.suggestions";
  readonly plainTextPaste: "editor.editRefused.pastePlainText";
  readonly hyperlink: "editor.editRefused.hyperlink";
  readonly hostTransaction: "editor.changeNotApplied";
} = {
  insertSymbol: "editor.editRefused.insertSymbol",
  insertPicture: "editor.editRefused.insertPicture",
  replacePicture: "editor.editRefused.replacePicture",
  pictureLayout: "editor.editRefused.pictureChange",
  pictureProperties: "editor.editRefused.pictureChange",
  contentControl: "editor.editRefused.contentControl",
  suggestions: "editor.editRefused.suggestions",
  plainTextPaste: "editor.editRefused.pastePlainText",
  hyperlink: "editor.editRefused.hyperlink",
  hostTransaction: "editor.changeNotApplied",
} as const satisfies Record<DocumentEditKind, string>;
