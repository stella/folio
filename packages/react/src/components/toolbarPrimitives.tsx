/**
 * Toolbar Primitives
 *
 * Shared UI building blocks for toolbar components.
 * Extracted to avoid circular imports between Toolbar and FormattingBar.
 */

import React from "react";
import type { ComponentPropsWithRef, CSSProperties, ReactNode } from "react";

import type { ToolbarReadOnly } from "@stll/folio-core/managers/EditorModeManager";
import type {
  ColorValue,
  ParagraphAlignment,
  Style,
  Theme,
} from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";
import type { TableAction } from "@stll/folio-core/utils/tableOperations";

import { cn } from "../lib/utils";
import { ControlReasonHint } from "../ui/control-reason-hint";
import { ChevronDownIcon } from "./editorIcons";
import { TOOLBAR_SEPARATOR_PX } from "./toolbarFit";
import {
  INERT_CONTROL_CLASS,
  readOnlyButtonProps,
  type ReadOnlyGate,
} from "./toolbarReadOnly";
import type { FontOption } from "./ui/FontPicker";
import type { ListState } from "./ui/ListButtons";

// ============================================================================
// TYPES
// ============================================================================

/**
 * Current formatting state of the selection
 */
export type SelectionFormatting = {
  /** Whether selected text is bold */
  bold?: boolean | undefined;
  /** Whether selected text is italic */
  italic?: boolean | undefined;
  /** Whether selected text is underlined */
  underline?: boolean | undefined;
  /** Whether selected text has strikethrough */
  strike?: boolean | undefined;
  /** Whether selected text is superscript */
  superscript?: boolean | undefined;
  /** Whether selected text is subscript */
  subscript?: boolean | undefined;
  /** Font family of selected text */
  fontFamily?: string | undefined;
  /** Font size of selected text (in half-points) */
  fontSize?: number | undefined;
  /** Text color */
  color?: string | undefined;
  /** Highlight color */
  highlight?: string | undefined;
  /** Paragraph alignment */
  alignment?: ParagraphAlignment | undefined;
  /** List state of the current paragraph */
  listState?: ListState | undefined;
  /** Line spacing in twips (OOXML value, 240 = single spacing) */
  lineSpacing?: number | undefined;
  /** Paragraph style ID */
  styleId?: string | undefined;
  /** Paragraph left indentation in twips */
  indentLeft?: number | undefined;
  /** Whether the paragraph is RTL (bidi) */
  bidi?: boolean | undefined;
};

/**
 * Formatting action types
 */
export type FormattingAction =
  | "bold"
  | "italic"
  | "underline"
  | "strikethrough"
  | "superscript"
  | "subscript"
  | "clearFormatting"
  | "bulletList"
  | "numberedList"
  | "indent"
  | "outdent"
  | "insertPageBreak"
  | "setRtl"
  | "setLtr"
  | { type: "toggleDirection" }
  | { type: "fontFamily"; value: string }
  | { type: "fontSize"; value: number }
  | { type: "textColor"; value: ColorValue | string }
  | { type: "highlightColor"; value: string }
  | { type: "alignment"; value: ParagraphAlignment }
  | { type: "lineSpacing"; value: number }
  | { type: "applyStyle"; value: string };

/**
 * Props for the Toolbar component
 */
export type ToolbarProps = {
  /** Current formatting of the selection */
  currentFormatting?: SelectionFormatting | undefined;
  /** Callback when a formatting action is triggered */
  onFormat?: ((action: FormattingAction) => void) | undefined;
  /** Callback for undo action */
  onUndo?: (() => void) | undefined;
  /** Callback for redo action */
  onRedo?: (() => void) | undefined;
  /** Whether undo is available */
  canUndo?: boolean | undefined;
  /** Whether redo is available */
  canRedo?: boolean | undefined;
  /**
   * Why the document cannot be edited, and whom to tell when an edit control
   * is used anyway. Edit controls stay focusable and describe the reason;
   * activating one calls `onEditAttempt` instead of its action. Omitted or
   * `null`: editable.
   */
  readOnly?: ToolbarReadOnly | null | undefined;
  /** Additional CSS class name */
  className?: string | undefined;
  /** Additional inline styles */
  style?: CSSProperties | undefined;
  /** Whether to enable keyboard shortcuts (default: true) */
  enableShortcuts?: boolean | undefined;
  /** Ref to the editor container for keyboard events */
  editorRef?: React.RefObject<HTMLElement | null> | undefined;
  /** Custom toolbar items to render */
  children?: ReactNode | undefined;
  /** Whether to show font family picker (default: true) */
  showFontPicker?: boolean | undefined;
  /**
   * Custom families for the font-family dropdown (strings and/or `FontOption`
   * objects). Omit to use the built-in defaults; an empty array renders an
   * empty dropdown. Normalized to `FontOption[]` before reaching the picker.
   */
  fontFamilies?: ReadonlyArray<string | FontOption> | undefined;
  /** Whether to show font size picker (default: true) */
  showFontSizePicker?: boolean | undefined;
  /** Whether to show text color picker (default: true) */
  showTextColorPicker?: boolean | undefined;
  /** Whether to show highlight color picker (default: true) */
  showHighlightColorPicker?: boolean | undefined;
  /** Whether to show alignment buttons (default: true) */
  showAlignmentButtons?: boolean | undefined;
  /** Whether to show list buttons (default: true) */
  showListButtons?: boolean | undefined;
  /** Whether to show line spacing picker (default: true) */
  showLineSpacingPicker?: boolean | undefined;
  /** Whether to show style picker (default: true) */
  showStylePicker?: boolean | undefined;
  /** Whether to show the format painter button (default: true) */
  showFormatPainter?: boolean | undefined;
  /** Whether the format painter is armed (drives the button's active state) */
  formatPainterActive?: boolean | undefined;
  /**
   * Arm the format painter: capture the current selection's formatting so the
   * next selection is painted. `sticky` (double-click) keeps it armed until Esc
   * or a toggle off; a single click disarms after one paint.
   */
  onFormatPainter?: ((sticky: boolean) => void) | undefined;
  /** Document styles for the style picker */
  documentStyles?: DeepReadonly<Style[]> | undefined;
  /** Theme for the style picker */
  theme?: DeepReadonly<Theme> | null | undefined;
  /** Callback for print action */
  onPrint?: (() => void) | undefined;
  /** Whether to show print button (default: true) */
  showPrintButton?: boolean | undefined;
  /** Whether to show zoom control (default: true) */
  showZoomControl?: boolean | undefined;
  /** Current zoom level (1.0 = 100%) */
  zoom?: number | undefined;
  /** Callback when zoom changes */
  onZoomChange?: ((zoom: number) => void) | undefined;
  /** Whether the rulers are currently visible (drives the toggle's active state) */
  rulerVisible?: boolean | undefined;
  /** Toggle the rulers on/off. The ruler control renders only when this is provided. */
  onToggleRuler?: (() => void) | undefined;
  /** Callback to refocus the editor after toolbar interactions */
  onRefocusEditor?: (() => void) | undefined;
  /** Callback when a table should be inserted */
  onInsertTable?: ((rows: number, columns: number) => void) | undefined;
  /** Whether to show table insert button (default: true) */
  showTableInsert?: boolean | undefined;
  /** Callback when user wants to insert an image */
  onInsertImage?: (() => void) | undefined;
  /** Callback when user wants to insert a page break */
  onInsertPageBreak?: (() => void) | undefined;
  /** Callback when user wants to insert a table of contents */
  onInsertTOC?: (() => void) | undefined;
  /** Callback when user wants to insert a symbol/special character */
  onInsertSymbol?: (() => void) | undefined;
  /** Callback when the user wants to link the selection. */
  onInsertLink?: (() => void) | undefined;
  /** Callback when the user wants to comment on the selection. */
  onAddComment?: (() => void) | undefined;
  /** Whether there is text to comment on (default: true). */
  canAddComment?: boolean | undefined;
  /** Callback when user wants to insert a shape */
  onInsertShape?: (data: {
    shapeType: string;
    width: number;
    height: number;
    fillColor?: string | undefined;
    fillType?: string | undefined;
    outlineWidth?: number | undefined;
    outlineColor?: string | undefined;
  }) => void;
  /** Image context when an image is selected */
  imageContext?: {
    wrapType: string;
    displayMode: string;
    cssFloat: string | null;
  } | null;
  /** Callback when image wrap type changes */
  onImageWrapType?: ((wrapType: string) => void) | undefined;
  /** Callback for image transform (rotate/flip) */
  onImageTransform?: (
    action: "rotateCW" | "rotateCCW" | "flipH" | "flipV",
  ) => void;
  /** Callback to open image properties dialog (alt text + border) */
  onOpenImageProperties?: (() => void) | undefined;
  /** Callback to open page setup dialog */
  onPageSetup?: (() => void) | undefined;
  /** Table context when cursor is in a table */
  tableContext?: {
    isInTable: boolean;
    rowCount?: number | undefined;
    columnCount?: number | undefined;
    canSplitCell?: boolean | undefined;
    hasMultiCellSelection?: boolean | undefined;
    cellBorderColor?: DeepReadonly<ColorValue> | undefined;
    cellBackgroundColor?: string | undefined;
  } | null;
  /** Callback when a table action is triggered */
  onTableAction?: ((action: TableAction) => void) | undefined;
};

/**
 * Props for individual toolbar buttons
 */
/**
 * Native button attributes and a ref a parent primitive may add, so a toolbar
 * button can itself be a popover or menu trigger rather than sit inside one.
 */
type ToolbarButtonPassThroughProps = Omit<
  ComponentPropsWithRef<"button">,
  | "aria-label"
  | "aria-pressed"
  | "children"
  | "className"
  | "disabled"
  | "onClick"
  | "onDoubleClick"
  | "title"
  | "type"
>;

export type ToolbarButtonProps = ToolbarButtonPassThroughProps & {
  /**
   * Pressed state of a toggle button. Omit for a plain action button: only a
   * toggle exposes `aria-pressed`.
   */
  active?: boolean | undefined;
  /** `false` where the content already shows the pressed state. */
  isActiveShown?: boolean | undefined;
  /** Nothing to act on: natively disabled, with no reason to give. */
  disabled?: boolean | undefined;
  /**
   * Why the button cannot act though it has something to act on (a locked
   * content control holds the change). It stays focusable (`aria-disabled`),
   * a press does nothing, and the reason is its accessible description and
   * hint. Ignored while `disabled`; wins over `readOnlyGate`, since editing
   * would not make it usable either.
   */
  disabledReason?: string | undefined;
  /**
   * The read-only gate of an edit control. Ignored while `disabled`: a control
   * with nothing to act on stays natively disabled, since editing would not
   * make it usable either.
   */
  readOnlyGate?: ReadOnlyGate | null | undefined;
  /** The button's name or shortcut ("Bold (Ctrl+B)"); never a reason. */
  title?: string | undefined;
  /** Click handler */
  onClick?: ((event: React.MouseEvent<HTMLButtonElement>) => void) | undefined;
  /** Double-click handler (e.g. format painter sticky mode) */
  onDoubleClick?: (() => void) | undefined;
  /** Button content */
  children: ReactNode;
  /** Additional CSS class name */
  className?: string | undefined;
  /** ARIA label for accessibility */
  ariaLabel?: string | undefined;
  /**
   * Explicit, locale-independent `data-testid`. Overrides the value derived
   * from the (localized) label so tests can target the button by a stable id.
   */
  testId?: string | undefined;
};

/**
 * Props for toolbar button groups
 */
export type ToolbarGroupProps = {
  /** Group label for accessibility */
  label?: string | undefined;
  /** Group content */
  children: ReactNode;
  /** Additional CSS class name */
  className?: string | undefined;
};

const SEPARATOR_STYLE = {
  marginInline: (TOOLBAR_SEPARATOR_PX - 1) / 2,
} satisfies CSSProperties;

// ============================================================================
// SUBCOMPONENTS
// ============================================================================

/**
 * Individual toolbar button with shadcn styling.
 * Compact editor chrome button.
 */
export function ToolbarButton({
  active,
  isActiveShown = true,
  disabled = false,
  disabledReason,
  readOnlyGate,
  title,
  onClick,
  onDoubleClick,
  children,
  className,
  ariaLabel,
  testId,
  onMouseDown,
  ...passThrough
}: ToolbarButtonProps): React.JSX.Element {
  const derivedTestId =
    toToolbarTestId(ariaLabel) ||
    toToolbarTestId(title, { stripParentheses: true });
  const resolvedTestId =
    testId ?? (derivedTestId ? `toolbar-${derivedTestId}` : undefined);

  const handleMouseDown = (e: React.MouseEvent<HTMLButtonElement>) => {
    // Keep the editor's selection while the toolbar is clicked.
    e.preventDefault();
    onMouseDown?.(e);
  };

  const gate =
    disabled || disabledReason !== undefined ? null : (readOnlyGate ?? null);
  const gated = gate === null ? null : readOnlyButtonProps(gate);
  const reason = disabled
    ? undefined
    : (disabledReason ?? gated?.disabledReason);
  const inert = disabled || reason !== undefined;
  // The name hint only while the button can explain itself otherwise; a
  // gated button says why through its ControlReasonHint instead.
  const nameHint = reason === undefined && title ? { title } : {};

  // The hint renders inside the button (its marker; the hint itself is
  // portaled), so the button stays one element in every state and keeps
  // focus when it becomes gated or editable.
  return (
    <button
      {...passThrough}
      {...nameHint}
      type="button"
      className={cn(
        "flex h-8 w-8 shrink-0 items-center justify-center rounded-md",
        "transition-colors duration-100",
        "antialiased",
        "text-[var(--doc-text)] hover:bg-[var(--doc-primary-light)]",
        active &&
          isActiveShown &&
          "bg-[var(--doc-primary-light)] text-[var(--doc-text)] hover:bg-[var(--doc-primary-light)]",
        inert && INERT_CONTROL_CLASS,
        className,
      )}
      onMouseDown={handleMouseDown}
      onClick={gated?.onClick ?? (inert ? undefined : onClick)}
      onKeyDown={gated?.onKeyDown ?? passThrough.onKeyDown}
      onDoubleClick={inert ? undefined : onDoubleClick}
      disabled={disabled}
      aria-disabled={reason === undefined ? undefined : true}
      aria-pressed={active}
      aria-label={ariaLabel || title}
      data-testid={resolvedTestId}
    >
      {children}
      {reason !== undefined && (
        <ControlReasonHint reason={reason} label={title} />
      )}
    </button>
  );
}

type ReadOnlyPickerProps = {
  gate: ReadOnlyGate;
  /** What the picker sets ("Font"); its name starts with this. */
  ariaLabel: string;
  /** The picker's current value, shown where its trigger would be. */
  children: ReactNode;
  /** The current value as text, when `children` shows it as an icon. */
  valueLabel?: string | undefined;
  width?: CSSProperties["width"] | undefined;
  labelStyle?: CSSProperties | undefined;
  className?: string | undefined;
  testId?: string | undefined;
};

/**
 * A dropdown picker while read-only: its trigger's place and current value,
 * but no popup to open. The design-system select/popover a picker renders
 * otherwise only takes native `disabled`, which would make it unreachable.
 * Unlike a select it has no value semantics, so its name carries the value:
 * "Font Arial", not just "Font".
 */
export function ReadOnlyPicker({
  gate,
  ariaLabel,
  children,
  valueLabel,
  width,
  labelStyle,
  className,
  testId,
}: ReadOnlyPickerProps): React.JSX.Element {
  const purposeId = React.useId();
  const valueId = React.useId();
  const style = React.useMemo(
    () => (width === undefined ? undefined : { width }),
    [width],
  );
  return (
    <ToolbarButton
      readOnlyGate={gate}
      ariaLabel={ariaLabel}
      aria-labelledby={`${purposeId} ${valueId}`}
      testId={testId}
      className={cn(
        "folio-toolbar-picker gap-0.5",
        width !== undefined && "px-2",
        className,
      )}
      style={style}
    >
      <span id={purposeId} hidden>
        {ariaLabel}
      </span>
      {valueLabel === undefined ? (
        <span
          id={valueId}
          className="min-w-0 truncate text-sm"
          style={labelStyle}
        >
          {children}
        </span>
      ) : (
        <>
          <span id={valueId} hidden>
            {valueLabel}
          </span>
          {children}
        </>
      )}
      <ChevronDownIcon size={12} className="shrink-0" />
    </ToolbarButton>
  );
}

type KeepFocusAcrossSwapProps = {
  /** Flips when the subtree swaps one control for another in the same place. */
  swapped: boolean;
  children: ReactNode;
};

/**
 * Keeps keyboard focus when a read-only stand-in gives way to the real picker
 * (or back): the focused element unmounts in the swap, which would drop focus
 * to `<body>` right when a host unlocks editing from that control.
 * `getSnapshotBeforeUpdate` is the one hook that runs before React removes the
 * old element, so it can still see where focus was.
 */
export class KeepFocusAcrossSwap extends React.Component<KeepFocusAcrossSwapProps> {
  private readonly scopeRef = React.createRef<HTMLSpanElement>();

  override getSnapshotBeforeUpdate(
    prevProps: KeepFocusAcrossSwapProps,
  ): boolean {
    const scope = this.scopeRef.current;
    return (
      prevProps.swapped !== this.props.swapped &&
      scope !== null &&
      scope.contains(document.activeElement)
    );
  }

  override componentDidUpdate(
    _prevProps: KeepFocusAcrossSwapProps,
    _prevState: unknown,
    hadFocus: boolean,
  ): void {
    if (!hadFocus) return;
    this.scopeRef.current
      ?.querySelector<HTMLElement>('button, [role="combobox"]')
      ?.focus();
  }

  override render(): React.JSX.Element {
    return (
      <span ref={this.scopeRef} className="contents">
        {this.props.children}
      </span>
    );
  }
}

function toToolbarTestId(
  value: string | undefined,
  options: { stripParentheses?: boolean } = {},
): string | undefined {
  if (!value) {
    return undefined;
  }

  const normalized = options.stripParentheses
    ? stripParentheticalText(value)
    : value;
  return normalized.trim().toLowerCase().split(/\s+/u).join("-");
}

function stripParentheticalText(value: string): string {
  let result = "";
  let depth = 0;
  for (const char of value) {
    if (char === "(") {
      depth++;
      continue;
    }
    if (char === ")") {
      depth = Math.max(0, depth - 1);
      continue;
    }
    if (depth === 0) {
      result += char;
    }
  }
  return result;
}

/**
 * Toolbar button group. No built-in border; use ToolbarSeparator between groups.
 */
export function ToolbarGroup({
  label,
  children,
  className,
}: ToolbarGroupProps): React.JSX.Element {
  return (
    <div
      className={cn("flex items-center gap-0.5", className)}
      role="group"
      aria-label={label}
    >
      {children}
    </div>
  );
}

/** The line between two sections of the bar. Its size is part of what the bar
 *  counts when it decides which tools fit. */
export function ToolbarSeparator(): React.JSX.Element {
  return (
    <div
      className="h-5 w-px shrink-0 bg-[var(--doc-border)]"
      role="separator"
      style={SEPARATOR_STYLE}
    />
  );
}
