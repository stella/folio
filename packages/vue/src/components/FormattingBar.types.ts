/**
 * Types for `FormattingBar.vue`, kept in a plain `.ts` module so the package's
 * public `index.ts` can re-export `FormattingBarProps` without resolving a
 * `.vue` SFC. A plain `tsc` (e.g. the Nuxt adapter's typecheck) sees `.vue`
 * imports only through an ambient default-export shim, so named type exports
 * must live in `.ts` files.
 */

import type { ToolbarReadOnly } from "@stll/folio-core/managers/EditorModeManager";
import type { ColorValue, Theme } from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";

import type { ListState } from "../utils/listState";
import type { ParagraphAlignment } from "./ui/AlignmentButtons.types";
import type { StyleOption } from "./ui/StylePicker.types";

/**
 * The controls the minimal bar can emit. Mirrors the relevant subset of
 * React's `FormattingAction` (packages/react/src/components/toolbarPrimitives.tsx):
 * mark toggles + list/indent verbs, plus the object-shaped alignment / style /
 * text-color intents.
 */
export type FormattingAction =
  | "bold"
  | "italic"
  | "underline"
  | "bulletList"
  | "numberedList"
  | "indent"
  | "outdent"
  | { type: "alignment"; value: ParagraphAlignment }
  | { type: "applyStyle"; value: string }
  | { type: "textColor"; value: ColorValue | string };

/**
 * Current formatting of the selection driving the bar's active states.
 * Mirrors the fields React's `SelectionFormatting` exposes that the minimal
 * bar reads.
 */
export type SelectionFormatting = {
  /** Whether selected text is bold. */
  bold?: boolean | undefined;
  /** Whether selected text is italic. */
  italic?: boolean | undefined;
  /** Whether selected text is underlined. */
  underline?: boolean | undefined;
  /** Text color (hex, with or without a leading `#`). */
  color?: string | undefined;
  /** Paragraph alignment. */
  alignment?: ParagraphAlignment | undefined;
  /** List state of the current paragraph. */
  listState?: ListState | undefined;
  /** Paragraph style id. */
  styleId?: string | undefined;
  /** Paragraph left indentation in twips. */
  indentLeft?: number | undefined;
};

export type FormattingBarProps = {
  /** Current formatting of the selection (drives active states). */
  currentFormatting?: SelectionFormatting;
  /**
   * Why the document cannot be edited, and whom to tell when an edit control
   * is used anyway. Edit controls stay focusable and describe the reason;
   * activating one calls `onEditAttempt` instead of emitting. Omitted or
   * `null`: editable.
   */
  readOnly?: ToolbarReadOnly | null | undefined;
  /** Whether undo is available. */
  canUndo?: boolean | undefined;
  /** Whether redo is available. */
  canRedo?: boolean | undefined;
  /** Additional CSS class name. */
  className?: string | undefined;
  /** Whether to show the paragraph-style picker (default: true). */
  showStylePicker?: boolean | undefined;
  /** Whether to show the text-color picker (default: true). */
  showTextColorPicker?: boolean | undefined;
  /** Whether to show the alignment control (default: true). */
  showAlignmentButtons?: boolean | undefined;
  /** Whether to show the list + indent controls (default: true). */
  showListButtons?: boolean | undefined;
  /** Document styles for the style picker (Vue `StylePicker` option shape). */
  documentStyles?: StyleOption[];
  /** Document theme — feeds the color picker's theme-color matrix. */
  theme?: DeepReadonly<Theme> | null | undefined;
};
