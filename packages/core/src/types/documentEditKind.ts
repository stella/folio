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
  readonly contentControlValue: "contentControlValue";
  readonly contentControlContent: "contentControlContent";
  readonly contentControlRemoval: "contentControlRemoval";
  readonly tableOfContents: "tableOfContents";
  readonly plainTextPaste: "plainTextPaste";
  readonly hyperlink: "hyperlink";
} = {
  insertSymbol: "insertSymbol",
  insertPicture: "insertPicture",
  replacePicture: "replacePicture",
  /** Size, rotation, flip, wrapping, position or place of a picture. */
  pictureLayout: "pictureLayout",
  /** Alternative text or border of a picture. */
  pictureProperties: "pictureProperties",
  contentControlValue: "contentControlValue",
  contentControlContent: "contentControlContent",
  contentControlRemoval: "contentControlRemoval",
  tableOfContents: "tableOfContents",
  plainTextPaste: "plainTextPaste",
  hyperlink: "hyperlink",
} as const;

export type DocumentEditKind =
  (typeof DOCUMENT_EDIT_KIND)[keyof typeof DOCUMENT_EDIT_KIND];

/** The catalog notice that names a refused edit for the user. */
export const DOCUMENT_EDIT_NOTICE_KEY: {
  readonly insertSymbol: "editor.editRefused.insertSymbol";
  readonly insertPicture: "editor.editRefused.insertPicture";
  readonly replacePicture: "editor.editRefused.replacePicture";
  readonly pictureLayout: "editor.editRefused.pictureChange";
  readonly pictureProperties: "editor.editRefused.pictureChange";
  readonly contentControlValue: "editor.editRefused.contentControl";
  readonly contentControlContent: "editor.editRefused.contentControl";
  readonly contentControlRemoval: "editor.editRefused.contentControl";
  readonly tableOfContents: "editor.editRefused.tableOfContents";
  readonly plainTextPaste: "editor.editRefused.pastePlainText";
  readonly hyperlink: "editor.editRefused.hyperlink";
} = {
  insertSymbol: "editor.editRefused.insertSymbol",
  insertPicture: "editor.editRefused.insertPicture",
  replacePicture: "editor.editRefused.replacePicture",
  pictureLayout: "editor.editRefused.pictureChange",
  pictureProperties: "editor.editRefused.pictureChange",
  contentControlValue: "editor.editRefused.contentControl",
  contentControlContent: "editor.editRefused.contentControl",
  contentControlRemoval: "editor.editRefused.contentControl",
  tableOfContents: "editor.editRefused.tableOfContents",
  plainTextPaste: "editor.editRefused.pastePlainText",
  hyperlink: "editor.editRefused.hyperlink",
} as const satisfies Record<DocumentEditKind, string>;
