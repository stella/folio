/**
 * ProseMirror Integration for DOCX Editor
 *
 * This module provides ProseMirror-based editing:
 * - Schema for DOCX document structure
 * - Bidirectional conversion between Document and PM
 * - Plugins for selection tracking
 * - Commands for formatting
 * - Extension system for schema, plugins, and keymaps
 */

// Schema
export { schema, singletonManager } from "./schema";
export type {
  ParagraphAttrs,
  ImageAttrs,
  TextColorAttrs,
  UnderlineAttrs,
  FontSizeAttrs,
  FontFamilyAttrs,
  HyperlinkAttrs,
} from "./schema";

// Conversion
export { toProseDoc, createEmptyDoc, fromProseDoc } from "./conversion";
export type {
  FromProseDocOptions,
  ProjectionReuse,
  ToProseDocOptions,
} from "./conversion";

// Validation
export {
  assertValidProseMirrorDocument,
  formatProseMirrorDocumentIssues,
  validateProseMirrorDocument,
} from "./validation";
export type {
  ProseMirrorDocumentValidationIssue,
  ValidateProseMirrorDocumentResult,
} from "./validation";

// Styles
export { StyleResolver, createStyleResolver } from "./styles";
export type { ResolvedParagraphStyle } from "./styles";

// Selection state utilities
export { extractSelectionState } from "./selectionState";
export type { SelectionState } from "./selectionState";
export {
  isInListState,
  listStateLevel,
  NO_LIST_STATE,
  resolveListState,
  sameListState,
} from "./listState";
export type { ActiveListState, ListState, ListType } from "./listState";
export {
  listNumberingMenuState,
  NO_LIST_NUMBERING_MENU,
  type ListNumberingMenuState,
} from "./listNumbering";

// Re-export TextSelection for restoring selections after toolbar interactions
export { TextSelection } from "prosemirror-state";
export { ensureParaIdsInState } from "./paraIds";

// Plugins (selection tracker only — keymaps are now in extension system)
export {
  createSelectionTrackerPlugin,
  extractSelectionContext,
  getSelectionContext,
  selectionTrackerKey,
  createDocumentStylesPlugin,
  getDocumentStyleResolver,
  getDocumentBuiltInStyles,
  documentStylesKey,
} from "./plugins";
export type { SelectionContext, SelectionChangeCallback } from "./plugins";

// Commands
export {
  // Text formatting
  toggleBold,
  toggleItalic,
  toggleUnderline,
  toggleStrike,
  toggleSuperscript,
  toggleSubscript,
  setTextColor,
  clearTextColor,
  setHighlight,
  clearHighlight,
  setFontSize,
  clearFontSize,
  setFontFamily,
  clearFontFamily,
  clearFormatting,
  isMarkActive,
  getMarkAttr,
  // Hyperlink commands
  isHyperlinkActive,
  getHyperlinkAttrs,
  getSelectedText,
  setHyperlink,
  removeHyperlink,
  insertHyperlink,
  // Paragraph formatting
  setAlignment,
  alignLeft,
  alignCenter,
  alignRight,
  alignJustify,
  setLineSpacing,
  increaseIndent,
  decreaseIndent,
  setIndentLeft,
  setIndentRight,
  setIndentFirstLine,
  addTabStop,
  removeTabStop,
  toggleBulletList,
  toggleNumberedList,
  increaseListLevel,
  decreaseListLevel,
  removeList,
  restartNumbering,
  continueNumbering,
  setNumberingValue,
  getParagraphAlignment,
  getParagraphBidi,
  isInList,
  getListInfo,
  applyStyle,
  clearStyle,
  getStyleId,
  toggleBidi,
  setRtl,
  setLtr,
  // Table operations
  isInTable,
  getTableContext,
  insertTable,
  addRowAbove,
  addRowBelow,
  deleteRow,
  addColumnLeft,
  addColumnRight,
  deleteColumn,
  deleteTable,
  selectTable,
  selectRow,
  selectColumn,
  mergeCells,
  splitCell,
  setTableBorderPreset,
  setTableBorders,
  removeTableBorders,
  setAllTableBorders,
  setOutsideTableBorders,
  setInsideTableBorders,
  setCellBorder,
  setCellVerticalAlign,
  setCellMargins,
  setCellTextDirection,
  toggleNoWrap,
  setRowHeight,
  toggleHeaderRow,
  distributeColumns,
  autoFitContents,
  setTableProperties,
  applyTableStyle,
  clearTableCellBordersAndFills,
  setCellFillColor,
  setTableBorderColor,
  setTableBorderWidth,
  // Format painter (copy/paste character formatting)
  captureFormatMarks,
  applyFormatMarks,
  PAINTABLE_MARK_NAMES,
  // Page break
  insertPageBreak,
  // Table of Contents
  generateTableOfContents,
} from "./commands";
export type {
  TableContextInfo,
  BorderPreset,
  TableBorderPreset,
} from "./commands";
export {
  BUILTIN_TABLE_STYLES,
  type TableStylePreset,
} from "./styles/tableStylePresets";
// The border shape `setCellBorder` and `applyTableStyle` take; an adapter that
// builds a preset needs to name it.
export type {
  TableBorderCommandSpec,
  TableCellBorderCommandSpec,
} from "./extensions/types";
export type { CapturedTextFormatting } from "./commands";

// View-level insert helpers (image / table / page break / table of contents)
export {
  ImageFileError,
  type ImageFileOutcome,
  insertImageFromFile,
  insertPageBreakInView,
  insertTableInView,
  insertTableOfContentsInView,
} from "./insertOperations";
