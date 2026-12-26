/**
 * FormattingBar: the toolbar of a document, one row at every width.
 *
 * Tools stand in the bar by importance (`RANKING`) for as long as they fit;
 * the others are rows of the "…" popup. The tracking mode stands at the end of
 * the bar at every width.
 */

import React, {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import type { CSSProperties, ReactNode } from "react";

import { useTranslations } from "use-intl";

import { isFocusInInputLike } from "@stll/folio-core/managers/editorShortcuts";
import { refuseReadOnlyKey } from "@stll/folio-core/paged-layout/readOnlyEditAttempt";
import type { ParagraphAlignment } from "@stll/folio-core/types/document";
import { resolveHighlightColor } from "@stll/folio-core/utils/colorResolver";

import { cn } from "../lib/utils";
import { useFolioUI } from "../ui/folio-ui";
import type { ColorPreset } from "../ui/folio-ui";
import { PopupDirectionProvider } from "../ui/popupDirection";
import { containedHandler } from "../utils/contained-handler";
import {
  ALargeSmallIcon,
  AlignLeftIcon,
  BaselineIcon,
  BoldIcon,
  HighlighterIcon,
  ImageIcon,
  IndentIncreaseIcon,
  ItalicIcon,
  LinkIcon,
  ListIcon,
  MessageSquarePlusIcon,
  MinusIcon,
  MoreHorizontalIcon,
  MoreVerticalIcon,
  OmegaIcon,
  PaintbrushIcon,
  PilcrowIcon,
  PlusIcon,
  Redo2Icon,
  RulerIcon,
  SeparatorHorizontalIcon,
  TableIcon,
  TableOfContentsIcon,
  TypeIcon,
  UnderlineIcon,
  Undo2Icon,
  ZoomInIcon,
} from "./editorIcons";
import { shouldClaimRightAlignmentShortcut } from "./formattingShortcutPolicy";
import { HIGHLIGHT_PRESETS, nearestHighlightName } from "./highlightColors";
import { MORE_TOOLS_TEST_ID } from "./panelDrawer";
import { TOOLBAR_GAP_PX } from "./toolbarFit";
import {
  KeepFocusAcrossSwap,
  ReadOnlyPicker,
  ToolbarButton,
  ToolbarGroup,
  ToolbarSeparator,
} from "./toolbarPrimitives";
import type { FormattingAction, ToolbarProps } from "./toolbarPrimitives";
import { useReadOnlyGate } from "./toolbarReadOnly";
import {
  BarTool,
  createPopupFocus,
  type ToolbarAction,
  ToolbarRow,
  type ToolbarTool,
} from "./toolbarTools";
import {
  type TrackingModeControl,
  TrackingModePicker,
} from "./TrackingModePicker";
import { AlignmentButtons } from "./ui/AlignmentButtons";
import { FontPicker } from "./ui/FontPicker";
import { FontSizePicker } from "./ui/FontSizePicker";
import { createDefaultListState, ListButtons } from "./ui/ListButtons";
import { normalizeFontFamilies } from "./ui/normalizeFontFamilies";
import { StylePicker } from "./ui/StylePicker";
import { ZoomControl } from "./ui/ZoomControl";
import {
  TOOLBAR_LABEL_ID,
  TOOLBAR_TOOL_ATTRIBUTE,
  useToolbarFit,
} from "./useToolbarFit";

const ICON_SIZE = 16;
/** The sizes Word accepts, in points. */
const MIN_FONT_SIZE_PT = 1;
const MAX_FONT_SIZE_PT = 1638;

const stopPropagation = (event: React.MouseEvent) => event.stopPropagation();

/** Default grid the Insert Table button requests (the toolbar has no size picker). */
const DEFAULT_TABLE_ROWS = 2;
const DEFAULT_TABLE_COLUMNS = 2;

/** Document color presets — hex values for OOXML compatibility. */
const DOCUMENT_COLOR_PRESETS: ColorPreset[] = [
  { label: "Black", value: "000000" },
  { label: "White", value: "FFFFFF" },
  { label: "Dark Red", value: "C00000" },
  { label: "Red", value: "FF0000" },
  { label: "Orange", value: "FFC000" },
  { label: "Yellow", value: "FFFF00" },
  { label: "Light Green", value: "92D050" },
  { label: "Green", value: "00B050" },
  { label: "Teal", value: "008080" },
  { label: "Light Blue", value: "00B0F0" },
  { label: "Blue", value: "0070C0" },
  { label: "Dark Blue", value: "002060" },
  { label: "Purple", value: "7030A0" },
  { label: "Dark Gray", value: "404040" },
  { label: "Medium Gray", value: "808080" },
  { label: "Light Gray", value: "C0C0C0" },
];

/** Every tool the bar can hold, the one that stays longest first; all others
 *  stand in the "…" popup at every width. `label` is the tracking mode's name:
 *  before it only its icon stands. */
const RANKING = [
  "history",
  "emphasis",
  "comment",
  "style",
  "lists",
  "label",
  "font",
  "fontSize",
  "color",
  "highlight",
  "alignment",
  "link",
  "host",
  "changes",
] as const;

type BarToolId = Exclude<(typeof RANKING)[number], "label">;
type ToolId = (typeof OVERFLOW_BLOCKS)[number][number][number];

type RankedTool =
  { type: "label" } | { type: "tool"; id: BarToolId; section: string };

/** The order the tools stand in, in the bar. */
const BAR_ORDER = [
  "history",
  "style",
  "font",
  "fontSize",
  "emphasis",
  "color",
  "highlight",
  "lists",
  "alignment",
  "comment",
  "link",
  "host",
  "changes",
] as const satisfies readonly BarToolId[];

/** Tools of one section stand side by side, with a line around them. */
const SECTION = {
  history: "history",
  style: "font",
  font: "font",
  fontSize: "font",
  emphasis: "text",
  color: "text",
  highlight: "text",
  lists: "paragraph",
  alignment: "paragraph",
  comment: "insert",
  link: "insert",
  host: "host",
  changes: "review",
} as const satisfies Record<BarToolId, string>;

/** The rows of the "…" popup, in blocks, with a place for every tool. Tools
 *  of one row share its name. */
const OVERFLOW_BLOCKS = [
  [["changes"], ["markup"]],
  [["comments", "commentAuthors"]],
  [["history"], ["emphasis"], ["comment"]],
  [["style"], ["font", "fontSize"], ["color", "highlight"], ["painter"]],
  [["lists", "indents"], ["alignment", "direction"], ["link"], ["insert"]],
  [["zoom"], ["ruler"], ["outline"]],
  [["host"]],
] as const;

/** The keys name the place, not what stands in it now, so a tool that joins or
 *  leaves the popup does not replace the elements around it. */
type OverflowBlock = {
  key: ToolId;
  rows: {
    key: ToolId;
    tools: readonly [ToolbarTool, ...ToolbarTool[]];
  }[];
};

/** Tools a host component of folio adds to the bar's own. */
export type ExtraToolbarTools = Partial<
  Record<
    "changes" | "markup" | "outline" | "comments" | "commentAuthors",
    Omit<ToolbarTool, "id">
  >
>;

export type FormattingBarProps = {
  /** Host tools. Without room they stand in the "…" popup like any other. */
  children?: ReactNode;
  /** The switch between editing and suggesting. Omit it where the reader may
   *  not change how edits are recorded. */
  trackingMode?: TrackingModeControl | undefined;
  /** Display label for the style picker when the backing document is hydrating. */
  stylePickerLabel?: string | undefined;
  /** Computed preview style for the hydrating style picker label. */
  stylePickerLabelStyle?: CSSProperties | undefined;
} & ToolbarProps;

export function FormattingBar(props: FormattingBarProps): React.JSX.Element {
  return <EditorBar {...props} />;
}

type FormatPainterPress = { onClick: () => void; onDoubleClick: () => void };

const useFormatPainterPress = (
  onFormatPainter: ToolbarProps["onFormatPainter"],
): FormatPainterPress => {
  // Format painter: a single click arms a one-shot paint, a double-click arms
  // the sticky (keep-on) mode. A real double-click also fires `click` first, so
  // native `click`/`dblclick` race on one button (arm → toggle-off → sticky) and
  // settle wrong; the one-shot arm is deferred instead, letting a second click
  // within the window pre-empt it. 300ms matches the platform double-click feel.
  const painterClickTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  useEffect(
    () => () => {
      if (painterClickTimer.current) {
        clearTimeout(painterClickTimer.current);
      }
    },
    [],
  );

  const handleFormatPainterClick = useCallback(() => {
    if (!onFormatPainter) {
      return;
    }
    if (painterClickTimer.current) {
      clearTimeout(painterClickTimer.current);
    }
    painterClickTimer.current = setTimeout(() => {
      painterClickTimer.current = null;
      onFormatPainter(false);
    }, 300);
  }, [onFormatPainter]);

  const handleFormatPainterDoubleClick = useCallback(() => {
    if (!onFormatPainter) {
      return;
    }
    if (painterClickTimer.current) {
      clearTimeout(painterClickTimer.current);
      painterClickTimer.current = null;
    }
    onFormatPainter(true);
  }, [onFormatPainter]);

  return {
    onClick: handleFormatPainterClick,
    onDoubleClick: handleFormatPainterDoubleClick,
  };
};

/** A control that opens a list, a menu or a popup. */
const OPENER = '[aria-haspopup], [aria-expanded], [role="combobox"]';

type EditorBarProps = FormattingBarProps & {
  extraTools?: ExtraToolbarTools | undefined;
  /** Whether the document holds tracked changes: only then the tools that
   *  settle them may stand in the bar. */
  hasTrackedChanges?: boolean | undefined;
};

/** The bar with the tools only folio's own editor can fill. */
export function EditorBar(props: EditorBarProps): React.JSX.Element {
  const {
    currentFormatting = {},
    onFormat,
    onUndo,
    onRedo,
    canUndo = false,
    canRedo = false,
    readOnly,
    className,
    style,
    enableShortcuts = true,
    editorRef,
    children,
    showStylePicker = true,
    showFormatPainter = true,
    formatPainterActive = false,
    onFormatPainter,
    showFontPicker = true,
    fontFamilies,
    showFontSizePicker = true,
    showTextColorPicker = true,
    showAlignmentButtons = true,
    showListButtons = true,
    showZoomControl,
    zoom,
    onZoomChange,
    rulerVisible = false,
    onToggleRuler,
    documentStyles,
    theme,
    onRefocusEditor,
    onInsertImage,
    onInsertTable,
    showTableInsert = true,
    onInsertPageBreak,
    onInsertTOC,
    onInsertSymbol,
    onInsertLink,
    onAddComment,
    canAddComment = true,
    showHighlightColorPicker = true,
    trackingMode,
    extraTools,
    hasTrackedChanges = false,
    stylePickerLabel,
    stylePickerLabelStyle,
  } = props;

  const folioUI = useFolioUI();
  const {
    Root: Popover,
    Trigger: PopoverTrigger,
    Popup: PopoverPopup,
  } = folioUI.Popover;
  const ColorPicker = folioUI.ColorPicker;
  const t = useTranslations("folio");
  const readOnlyGate = useReadOnlyGate(readOnly);
  const gated = readOnlyGate !== null;
  const barRef = useRef<HTMLDivElement>(null);
  const [popupFocus] = useState(createPopupFocus);
  const attachPopup = useCallback(
    (element: HTMLElement | null) => popupFocus.attach(element),
    [popupFocus],
  );
  // Every formatting path, shortcuts included, ends here: while read-only it
  // reports the attempt instead. Controls never reach it then (they are gated).
  const handleFormat = useCallback(
    (action: FormattingAction) => {
      if (readOnlyGate) {
        readOnlyGate.onEditAttempt();
        return;
      }
      popupFocus.run(() => onFormat?.(action));
    },
    [readOnlyGate, onFormat, popupFocus],
  );
  /** After a choice in the bar the person goes on in the text; in the popup
   *  they go on there. */
  const refocusFromBar = useCallback(() => {
    requestAnimationFrame(() => {
      if (!popupFocus.isOpen()) onRefocusEditor?.();
    });
  }, [onRefocusEditor, popupFocus]);
  const handleBold = useCallback(() => handleFormat("bold"), [handleFormat]);
  const handleItalic = useCallback(
    () => handleFormat("italic"),
    [handleFormat],
  );
  const handleUnderline = useCallback(
    () => handleFormat("underline"),
    [handleFormat],
  );

  const handleUndo = useCallback(() => {
    if (canUndo && onUndo) {
      onUndo();
    }
  }, [canUndo, onUndo]);

  const handleRedo = useCallback(() => {
    if (canRedo && onRedo) {
      onRedo();
    }
  }, [canRedo, onRedo]);

  const painter = useFormatPainterPress(onFormatPainter);

  // FormattingBar is a guarded React Compiler bailout, so this memo remains
  // load-bearing: it keeps a stable list reference across renders (undefined
  // falls back to defaults).
  const fontPickerOptions = useMemo(
    () => normalizeFontFamilies(fontFamilies),
    [fontFamilies],
  );

  const handleFontFamilyChange = useCallback(
    (fontFamily: string) => {
      handleFormat({ type: "fontFamily", value: fontFamily });
      refocusFromBar();
    },
    [handleFormat, refocusFromBar],
  );

  const handleFontSizeChange = useCallback(
    (sizePt: number) => {
      handleFormat({ type: "fontSize", value: sizePt });
      refocusFromBar();
    },
    [handleFormat, refocusFromBar],
  );

  const handleTextColorSelect = useCallback(
    (hex: string) => {
      handleFormat({ type: "textColor", value: { rgb: hex } });
      refocusFromBar();
    },
    [handleFormat, refocusFromBar],
  );

  const handleTextColorClear = useCallback(() => {
    handleFormat({ type: "textColor", value: { auto: true } });
    refocusFromBar();
  }, [handleFormat, refocusFromBar]);

  const handleHighlightSelect = useCallback(
    (hex: string) => {
      handleFormat({
        type: "highlightColor",
        value: nearestHighlightName(hex),
      });
      refocusFromBar();
    },
    [handleFormat, refocusFromBar],
  );

  const handleHighlightClear = useCallback(() => {
    handleFormat({ type: "highlightColor", value: "none" });
    refocusFromBar();
  }, [handleFormat, refocusFromBar]);

  const handleAlignmentChange = useCallback(
    (alignment: ParagraphAlignment) => {
      handleFormat({ type: "alignment", value: alignment });
    },
    [handleFormat],
  );

  const handleToggleDirection = useCallback(() => {
    handleFormat({ type: "toggleDirection" });
  }, [handleFormat]);

  const handleBulletList = useCallback(() => {
    handleFormat("bulletList");
  }, [handleFormat]);

  const handleNumberedList = useCallback(() => {
    handleFormat("numberedList");
  }, [handleFormat]);

  const handleIndent = useCallback(() => {
    handleFormat("indent");
  }, [handleFormat]);

  const handleOutdent = useCallback(() => {
    handleFormat("outdent");
  }, [handleFormat]);

  const handleStyleChange = useCallback(
    (styleId: string) => {
      handleFormat({ type: "applyStyle", value: styleId });
      refocusFromBar();
    },
    [handleFormat, refocusFromBar],
  );

  // After an insert, return focus to the editor so the caret lands in the new
  // content. Mouse clicks refocus via the bar's mouse-up handler, but keyboard
  // activation (Tab + Enter/Space) does not, so each insert refocuses itself.
  const handleInsertImage = useCallback(() => {
    if (onInsertImage) {
      onInsertImage();
      requestAnimationFrame(() => onRefocusEditor?.());
    }
  }, [onInsertImage, onRefocusEditor]);

  const handleInsertTable = useCallback(() => {
    if (onInsertTable) {
      onInsertTable(DEFAULT_TABLE_ROWS, DEFAULT_TABLE_COLUMNS);
      requestAnimationFrame(() => onRefocusEditor?.());
    }
  }, [onInsertTable, onRefocusEditor]);

  const handleInsertPageBreak = useCallback(() => {
    if (onInsertPageBreak) {
      onInsertPageBreak();
      requestAnimationFrame(() => onRefocusEditor?.());
    }
  }, [onInsertPageBreak, onRefocusEditor]);

  const handleInsertTOC = useCallback(() => {
    if (onInsertTOC) {
      onInsertTOC();
      requestAnimationFrame(() => onRefocusEditor?.());
    }
  }, [onInsertTOC, onRefocusEditor]);

  const handleInsertSymbol = useCallback(() => {
    if (onInsertSymbol) {
      onInsertSymbol();
      requestAnimationFrame(() => onRefocusEditor?.());
    }
  }, [onInsertSymbol, onRefocusEditor]);

  // Keyboard shortcuts
  useEffect(() => {
    if (!enableShortcuts) {
      return;
    }

    const claimShortcut = (event: KeyboardEvent) => {
      event.preventDefault();
      event.stopPropagation();
      event.stopImmediatePropagation();
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (!(event.target instanceof HTMLElement)) {
        return;
      }
      const target = event.target;
      const editorContainer = editorRef?.current;
      const barContainer = barRef.current;
      if (
        !editorContainer?.contains(target) &&
        !barContainer?.contains(target)
      ) {
        return;
      }
      // Host content in the bar (a search box, a name field) keeps its own
      // keys. The bar's own pickers are buttons, never text entry.
      if (barContainer?.contains(target) && isFocusInInputLike(target, null)) {
        return;
      }

      const isCtrl = event.ctrlKey || event.metaKey;
      // Claim the shortcut; while read-only, refuse it instead.
      const claim = () => {
        claimShortcut(event);
        if (readOnlyGate === null) return true;
        refuseReadOnlyKey(event, readOnlyGate.onEditAttempt);
        return false;
      };

      // Cmd+Enter — page break
      if (isCtrl && event.key === "Enter") {
        if (claim()) {
          handleFormat("insertPageBreak");
        }
        return;
      }

      // Cmd+Shift shortcuts
      if (isCtrl && event.shiftKey) {
        switch (event.key) {
          case "=":
          case "+":
            if (claim()) {
              handleFormat("superscript");
            }
            return;
          case "8":
            if (claim()) {
              handleBulletList();
            }
            return;
          default:
            break;
        }
      }

      if (!isCtrl || event.altKey) {
        return;
      }

      switch (event.key.toLowerCase()) {
        case "b":
          if (claim()) {
            handleFormat("bold");
          }
          break;
        case "i":
          if (claim()) {
            handleFormat("italic");
          }
          break;
        case "u":
          if (claim()) {
            handleFormat("underline");
          }
          break;
        case "d":
          if (claim()) {
            handleFormat("strikethrough");
          }
          break;
        case "l":
          if (claim()) {
            handleAlignmentChange("left");
          }
          break;
        case "e":
          if (claim()) {
            handleAlignmentChange("center");
          }
          break;
        case "r":
          if (!shouldClaimRightAlignmentShortcut(event)) {
            break;
          }
          if (claim()) {
            handleAlignmentChange("right");
          }
          break;
        case "j":
          if (claim()) {
            handleAlignmentChange("both");
          }
          break;
        case "=":
          if (claim()) {
            handleFormat("subscript");
          }
          break;
        case "]":
          if (claim()) {
            handleIndent();
          }
          break;
        case "[":
          if (claim()) {
            handleOutdent();
          }
          break;
        default:
          break;
      }
    };

    document.addEventListener("keydown", handleKeyDown, true);
    return () => document.removeEventListener("keydown", handleKeyDown, true);
  }, [
    enableShortcuts,
    readOnlyGate,
    handleFormat,
    handleAlignmentChange,
    handleBulletList,
    handleIndent,
    handleOutdent,
    editorRef,
  ]);

  const handleBarMouseDown = useCallback((e: React.MouseEvent) => {
    if (!(e.target instanceof HTMLElement)) {
      e.preventDefault();
      return;
    }
    // A field, also a host's own, takes the press and keeps the focus.
    if (!isFocusInInputLike(e.target, null)) {
      e.preventDefault();
    }
  }, []);

  const handleBarMouseUp = useCallback(
    (e: React.MouseEvent) => {
      // A refused press leaves focus on the control that explains why.
      if (
        e.target instanceof Element &&
        e.target.closest('[aria-disabled="true"]') !== null
      ) {
        return;
      }
      if (isFocusInInputLike(e.target, null)) {
        return;
      }
      // Nor does the list a press opens lose the focus: it would close.
      if (e.target instanceof Element && e.target.closest(OPENER) !== null) {
        return;
      }
      requestAnimationFrame(() => onRefocusEditor?.());
    },
    [onRefocusEditor],
  );

  const fontColorLabel = t("fontColor");
  const fontColorSwatch = (() => {
    if (!currentFormatting.color) {
      return "#000000";
    }
    if (currentFormatting.color.startsWith("#")) {
      return currentFormatting.color;
    }
    return `#${currentFormatting.color}`;
  })();
  const fontColorValueLabel = currentFormatting.color
    ? fontColorSwatch.toUpperCase()
    : t("colorPicker.automatic");
  const fontColorIcon = useMemo(
    () => <SwatchIcon color={fontColorSwatch} Icon={BaselineIcon} />,
    [fontColorSwatch],
  );
  // The picker renders this button as its own popover trigger.
  const fontColorTrigger = useMemo(
    () => (
      <ToolbarButton title={fontColorLabel} ariaLabel={fontColorLabel}>
        {fontColorIcon}
      </ToolbarButton>
    ),
    [fontColorLabel, fontColorIcon],
  );
  const highlightLabel = t("formattingBar.highlightColor");
  const highlightHex = resolveHighlightColor(currentFormatting.highlight);
  const highlightIcon = useMemo(
    () => (
      <SwatchIcon
        color={highlightHex || "transparent"}
        Icon={HighlighterIcon}
      />
    ),
    [highlightHex],
  );
  const highlightTrigger = useMemo(
    () => (
      <ToolbarButton title={highlightLabel} ariaLabel={highlightLabel}>
        {highlightIcon}
      </ToolbarButton>
    ),
    [highlightLabel, highlightIcon],
  );

  const fontSizePt =
    currentFormatting.fontSize === undefined
      ? undefined
      : currentFormatting.fontSize / 2;
  const decreaseFontSize = useCallback(() => {
    if (fontSizePt === undefined) return;
    handleFontSizeChange(Math.max(MIN_FONT_SIZE_PT, fontSizePt - 1));
  }, [fontSizePt, handleFontSizeChange]);
  const increaseFontSize = useCallback(() => {
    if (fontSizePt === undefined) return;
    handleFontSizeChange(Math.min(MAX_FONT_SIZE_PT, fontSizePt + 1));
  }, [fontSizePt, handleFontSizeChange]);

  const insertActions: ToolbarAction[] = [];
  const addInsert = (
    label: string,
    icon: ReactNode,
    onSelect: () => void,
    testId?: string,
  ) =>
    insertActions.push({
      label,
      icon,
      onSelect,
      readOnlyGate,
      after: "editor",
      testId,
    });
  // Each insert is opt-in: it stands only when the host handles it.
  if (onInsertImage) {
    addInsert(
      t("insertImage"),
      <ImageIcon size={ICON_SIZE} />,
      handleInsertImage,
    );
  }
  if (showTableInsert && onInsertTable) {
    addInsert(
      t("insertTable"),
      <TableIcon size={ICON_SIZE} />,
      handleInsertTable,
      "toolbar-insert-table",
    );
  }
  if (onInsertPageBreak) {
    addInsert(
      t("insertPageBreak"),
      <SeparatorHorizontalIcon size={ICON_SIZE} />,
      handleInsertPageBreak,
    );
  }
  if (onInsertTOC) {
    addInsert(
      t("insertTableOfContents"),
      <TableOfContentsIcon size={ICON_SIZE} />,
      handleInsertTOC,
    );
  }
  if (onInsertSymbol) {
    addInsert(
      t("dialogs.insertSymbol.title"),
      <OmegaIcon size={ICON_SIZE} />,
      handleInsertSymbol,
    );
  }

  const toolContents: Record<ToolId, Omit<ToolbarTool, "id"> | null> = {
    history: {
      label: t("historyGroup"),
      icon: <Undo2Icon size={ICON_SIZE} />,
      content: {
        type: "actions",
        actions: [
          {
            label: t("undo"),
            title: t("undoShortcut"),
            icon: <Undo2Icon size={ICON_SIZE} />,
            onSelect: handleUndo,
            disabled: !canUndo,
            readOnlyGate,
            after: "stay",
          },
          {
            label: t("redo"),
            title: t("redoShortcut"),
            icon: <Redo2Icon size={ICON_SIZE} />,
            onSelect: handleRedo,
            disabled: !canRedo,
            readOnlyGate,
            after: "stay",
          },
        ],
      },
    },
    style: showStylePicker
      ? {
          label: t("styleGroup"),
          icon: <TypeIcon size={ICON_SIZE} />,
          content: {
            type: "control",
            isFlexible: true,
            control: (
              <KeepFocusAcrossSwap swapped={gated}>
                <StylePicker
                  value={currentFormatting.styleId || "Normal"}
                  onChange={handleStyleChange}
                  styles={documentStyles}
                  theme={theme}
                  readOnlyGate={readOnlyGate}
                  displayLabel={stylePickerLabel}
                  displayLabelStyle={stylePickerLabelStyle}
                  className="shrink-0"
                  width={132}
                />
              </KeepFocusAcrossSwap>
            ),
          },
        }
      : null,
    font: showFontPicker
      ? {
          label: t("fontGroup"),
          icon: <ALargeSmallIcon size={ICON_SIZE} />,
          content: {
            type: "control",
            isFlexible: true,
            control: (
              <KeepFocusAcrossSwap swapped={gated}>
                <FontPicker
                  value={currentFormatting.fontFamily || "Arial"}
                  onChange={handleFontFamilyChange}
                  fonts={fontPickerOptions}
                  readOnlyGate={readOnlyGate}
                  width={132}
                  placeholder="Arial"
                />
              </KeepFocusAcrossSwap>
            ),
          },
        }
      : null,
    fontSize: showFontSizePicker
      ? {
          label: t("fontSize"),
          icon: <ALargeSmallIcon size={ICON_SIZE} />,
          content: {
            type: "control",
            control: (
              <ToolbarGroup label={t("fontSize")}>
                <ToolbarButton
                  ariaLabel={t("decreaseFontSize")}
                  className="w-7"
                  disabled={
                    fontSizePt === undefined || fontSizePt <= MIN_FONT_SIZE_PT
                  }
                  onClick={decreaseFontSize}
                  readOnlyGate={readOnlyGate}
                  title={t("decreaseFontSize")}
                >
                  <MinusIcon size={14} />
                </ToolbarButton>
                <KeepFocusAcrossSwap swapped={gated}>
                  <FontSizePicker
                    value={fontSizePt}
                    onChange={handleFontSizeChange}
                    readOnlyGate={readOnlyGate}
                    ariaLabel={t("fontSize")}
                    width={36}
                  />
                </KeepFocusAcrossSwap>
                <ToolbarButton
                  ariaLabel={t("increaseFontSize")}
                  className="w-7"
                  disabled={
                    fontSizePt === undefined || fontSizePt >= MAX_FONT_SIZE_PT
                  }
                  onClick={increaseFontSize}
                  readOnlyGate={readOnlyGate}
                  title={t("increaseFontSize")}
                >
                  <PlusIcon size={14} />
                </ToolbarButton>
              </ToolbarGroup>
            ),
          },
        }
      : null,
    emphasis: {
      label: t("textFormattingGroup"),
      icon: <BoldIcon size={ICON_SIZE} />,
      content: {
        type: "actions",
        actions: [
          {
            label: t("bold"),
            title: t("boldShortcut"),
            icon: <BoldIcon size={ICON_SIZE} />,
            onSelect: handleBold,
            active: currentFormatting.bold === true,
            readOnlyGate,
            after: "stay",
          },
          {
            label: t("italic"),
            title: t("italicShortcut"),
            icon: <ItalicIcon size={ICON_SIZE} />,
            onSelect: handleItalic,
            active: currentFormatting.italic === true,
            readOnlyGate,
            after: "stay",
          },
          {
            label: t("underline"),
            title: t("underlineShortcut"),
            icon: <UnderlineIcon size={ICON_SIZE} />,
            onSelect: handleUnderline,
            active: currentFormatting.underline === true,
            readOnlyGate,
            after: "stay",
          },
        ],
      },
    },
    color: showTextColorPicker
      ? {
          label: fontColorLabel,
          icon: <BaselineIcon size={ICON_SIZE} />,
          content: {
            type: "control",
            control: (
              <KeepFocusAcrossSwap swapped={gated}>
                {readOnlyGate ? (
                  <ReadOnlyPicker
                    gate={readOnlyGate}
                    ariaLabel={fontColorLabel}
                    valueLabel={fontColorValueLabel}
                  >
                    {fontColorIcon}
                  </ReadOnlyPicker>
                ) : (
                  <ColorPicker
                    presets={DOCUMENT_COLOR_PRESETS}
                    columns={8}
                    value={currentFormatting.color
                      ?.replace(/^#/u, "")
                      .toUpperCase()}
                    onSelect={handleTextColorSelect}
                    onClear={handleTextColorClear}
                    trigger={fontColorTrigger}
                  />
                )}
              </KeepFocusAcrossSwap>
            ),
          },
        }
      : null,
    highlight: showHighlightColorPicker
      ? {
          label: highlightLabel,
          icon: <HighlighterIcon size={ICON_SIZE} />,
          content: {
            type: "control",
            control: (
              <KeepFocusAcrossSwap swapped={gated}>
                {readOnlyGate ? (
                  <ReadOnlyPicker
                    gate={readOnlyGate}
                    ariaLabel={highlightLabel}
                    valueLabel={highlightHex || t("colorPicker.noColor")}
                  >
                    {highlightIcon}
                  </ReadOnlyPicker>
                ) : (
                  <ColorPicker
                    presets={HIGHLIGHT_PRESETS}
                    columns={8}
                    value={highlightHex.replace(/^#/u, "")}
                    onSelect={handleHighlightSelect}
                    onClear={handleHighlightClear}
                    trigger={highlightTrigger}
                  />
                )}
              </KeepFocusAcrossSwap>
            ),
          },
        }
      : null,
    painter:
      showFormatPainter && onFormatPainter
        ? {
            label: t("formatPainter"),
            icon: <PaintbrushIcon size={ICON_SIZE} />,
            content: {
              type: "actions",
              actions: [
                {
                  label: t("formatPainter"),
                  title: t("formatPainterShortcut"),
                  icon: <PaintbrushIcon size={ICON_SIZE} />,
                  onSelect: painter.onClick,
                  onDoubleClick: painter.onDoubleClick,
                  active: formatPainterActive,
                  readOnlyGate,
                  testId: "toolbar-format-painter",
                  after: "stay",
                },
              ],
            },
          }
        : null,
    lists: showListButtons
      ? {
          label: t("listsGroup"),
          icon: <ListIcon size={ICON_SIZE} />,
          content: {
            type: "control",
            control: (
              <ListButtons
                part="lists"
                listState={
                  currentFormatting.listState || createDefaultListState()
                }
                onBulletList={handleBulletList}
                onNumberedList={handleNumberedList}
                readOnlyGate={readOnlyGate}
              />
            ),
          },
        }
      : null,
    indents: showListButtons
      ? {
          label: t("listsGroup"),
          icon: <IndentIncreaseIcon size={ICON_SIZE} />,
          content: {
            type: "control",
            control: (
              <ListButtons
                part="indents"
                listState={
                  currentFormatting.listState || createDefaultListState()
                }
                onIndent={handleIndent}
                onOutdent={handleOutdent}
                readOnlyGate={readOnlyGate}
                hasIndent={(currentFormatting.indentLeft ?? 0) > 0}
              />
            ),
          },
        }
      : null,
    alignment: showAlignmentButtons
      ? {
          label: t("alignmentGroup"),
          icon: <AlignLeftIcon size={ICON_SIZE} />,
          content: {
            type: "control",
            control: (
              <KeepFocusAcrossSwap swapped={gated}>
                <AlignmentButtons
                  value={currentFormatting.alignment || "left"}
                  onChange={handleAlignmentChange}
                  readOnlyGate={readOnlyGate}
                />
              </KeepFocusAcrossSwap>
            ),
          },
        }
      : null,
    direction: showAlignmentButtons
      ? {
          label: t("textDirection"),
          icon: <PilcrowIcon size={ICON_SIZE} />,
          content: {
            type: "actions",
            actions: [
              {
                label: t("textDirection"),
                icon: <PilcrowIcon size={ICON_SIZE} />,
                onSelect: handleToggleDirection,
                active: currentFormatting.bidi === true,
                readOnlyGate,
                after: "stay",
              },
            ],
          },
        }
      : null,
    comment: onAddComment
      ? {
          label: t("comment"),
          icon: <MessageSquarePlusIcon size={ICON_SIZE} />,
          content: {
            type: "actions",
            actions: [
              {
                label: t("comment"),
                icon: <MessageSquarePlusIcon size={ICON_SIZE} />,
                onSelect: onAddComment,
                disabled: !gated && !canAddComment,
                readOnlyGate,
                testId: "toolbar-add-comment",
                after: "elsewhere",
              },
            ],
          },
        }
      : null,
    link: onInsertLink
      ? {
          label: t("formattingBar.insertLink"),
          icon: <LinkIcon size={ICON_SIZE} />,
          content: {
            type: "actions",
            actions: [
              {
                label: t("formattingBar.insertLink"),
                icon: <LinkIcon size={ICON_SIZE} />,
                onSelect: onInsertLink,
                readOnlyGate,
                testId: "toolbar-insert-link",
                after: "elsewhere",
              },
            ],
          },
        }
      : null,
    insert:
      insertActions.length > 0
        ? {
            label: t("insertGroup"),
            icon: <TableIcon size={ICON_SIZE} />,
            content: { type: "actions", actions: insertActions },
          }
        : null,
    changes: extraTools?.changes ?? null,
    markup: extraTools?.markup ?? null,
    outline: extraTools?.outline ?? null,
    comments: extraTools?.comments ?? null,
    commentAuthors: extraTools?.commentAuthors ?? null,
    ruler: onToggleRuler
      ? {
          label: t("ruler.toggle"),
          icon: <RulerIcon size={ICON_SIZE} />,
          content: {
            type: "actions",
            actions: [
              {
                label: t("ruler.toggle"),
                icon: <RulerIcon size={ICON_SIZE} />,
                onSelect: onToggleRuler,
                active: rulerVisible,
                testId: "toolbar-toggle-ruler",
                after: "stay",
              },
            ],
          },
        }
      : null,
    zoom:
      showZoomControl !== false &&
      zoom !== undefined &&
      onZoomChange !== undefined
        ? {
            label: t("zoomGroup"),
            icon: <ZoomInIcon size={ICON_SIZE} />,
            content: {
              type: "control",
              control: (
                <ZoomControl value={zoom} onChange={onZoomChange} compact />
              ),
            },
          }
        : null,
    host:
      React.Children.count(children) > 0
        ? {
            label: t("moreActions"),
            icon: <MoreVerticalIcon size={ICON_SIZE} />,
            content: { type: "host", control: children },
          }
        : null,
  };

  const tools = new Map<ToolId, ToolbarTool>();
  for (const id of OVERFLOW_BLOCKS.flat(2)) {
    const content = toolContents[id];
    if (content === null) continue;
    tools.set(id, { ...content, id });
  }
  const ranked: RankedTool[] = [];
  for (const id of RANKING) {
    if (id === "label") {
      if (trackingMode) ranked.push({ type: "label" });
    } else if (tools.has(id) && (id !== "changes" || hasTrackedChanges)) {
      ranked.push({ type: "tool", id, section: SECTION[id] });
    }
  }

  const mayStand: ReadonlySet<string> = new Set(
    ranked.flatMap((entry) => (entry.type === "tool" ? [entry.id] : [])),
  );
  const isMorePinned = [...tools.keys()].some((id) => !mayStand.has(id));

  const pinnedRef = useRef<HTMLDivElement>(null);
  const pinnedLabelRef = useRef<HTMLSpanElement>(null);
  const probeRef = useRef<HTMLSpanElement>(null);
  const probeButtonRef = useRef<HTMLSpanElement>(null);
  const moreRef = useRef<HTMLButtonElement>(null);
  const [fitRefs] = useState(() => ({
    bar: barRef,
    pinned: pinnedRef,
    pinnedLabel: pinnedLabelRef,
    probe: probeRef,
    probeButton: probeButtonRef,
    more: moreRef,
  }));
  const { direction, hidden, onFocusCapture, onBlurCapture } = useToolbarFit({
    refs: fitRefs,
    ranked,
    isMorePinned,
  });
  const isLabelled = !hidden.has(TOOLBAR_LABEL_ID);
  const standing = new Set<BarToolId>();
  for (const entry of ranked) {
    if (entry.type === "tool" && !hidden.has(entry.id)) standing.add(entry.id);
  }

  const barTools = BAR_ORDER.flatMap((id) => {
    const tool = tools.get(id);
    return tool !== undefined && standing.has(id)
      ? [{ id, tool, section: SECTION[id] }]
      : [];
  });
  const drawn: ReadonlySet<ToolId> = new Set(barTools.map(({ id }) => id));
  const overflowBlocks: OverflowBlock[] = [];
  for (const block of OVERFLOW_BLOCKS) {
    const rows: OverflowBlock["rows"] = [];
    for (const row of block) {
      const inPopup: ToolbarTool[] = [];
      for (const id of row) {
        const tool = tools.get(id);
        if (tool !== undefined && !drawn.has(id)) inPopup.push(tool);
      }
      const [first, ...rest] = inPopup;
      if (first !== undefined)
        rows.push({ key: row[0], tools: [first, ...rest] });
    }
    if (rows.length > 0) overflowBlocks.push({ key: block[0][0], rows });
  }

  const moreFormattingLabel = t("moreFormatting");
  const overflowTrigger = useMemo(
    () => (
      <ToolbarButton
        ariaLabel={moreFormattingLabel}
        onMouseUp={stopPropagation}
        ref={moreRef}
        testId={MORE_TOOLS_TEST_ID}
        title={moreFormattingLabel}
      >
        <MoreHorizontalIcon size={ICON_SIZE} />
      </ToolbarButton>
    ),
    [moreFormattingLabel],
  );

  return (
    <PopupDirectionProvider value={direction}>
      <div
        ref={barRef}
        className={cn(
          "relative flex h-11 w-full min-w-0 items-center rounded-xl border border-[var(--doc-border)] bg-[var(--doc-page)] px-1.5 shadow-[0_1px_3px_rgb(20_40_80/0.07)]",
          className,
        )}
        style={{ gap: TOOLBAR_GAP_PX, ...style }}
        role="toolbar"
        aria-label={t("formattingToolbar")}
        tabIndex={-1}
        data-folio-toolbar="true"
        onBlurCapture={onBlurCapture}
        onFocusCapture={onFocusCapture}
        onMouseDown={containedHandler(handleBarMouseDown)}
        onMouseUp={containedHandler(handleBarMouseUp)}
      >
        <span
          aria-hidden="true"
          className="pointer-events-none invisible absolute size-0 overflow-hidden text-sm"
        >
          <span className="inline-block whitespace-nowrap" ref={probeRef}>
            {[...tools.values()].map(({ label }) => label).join(" ")}
          </span>
          <span className="inline-block w-8" ref={probeButtonRef} />
        </span>
        {barTools.map(({ id, tool, section }, index) => (
          <React.Fragment key={id}>
            {index > 0 && barTools[index - 1]?.section !== section && (
              <ToolbarSeparator />
            )}
            <div
              className="flex shrink-0 items-center"
              {...{ [TOOLBAR_TOOL_ATTRIBUTE]: id }}
            >
              <BarTool tool={tool} />
            </div>
          </React.Fragment>
        ))}
        {overflowBlocks.length > 0 && (
          <Popover>
            <PopoverTrigger render={overflowTrigger} />
            <PopoverPopup
              align="end"
              className="flex max-h-[min(36rem,calc(100dvh-7rem))] w-[min(23rem,calc(100vw-24px))] flex-col overflow-y-auto p-1"
            >
              {/* The bar hands the focus back to the text after a press; in the
                popup it stays for the next one. */}
              {/* oxlint-disable-next-line jsx-a11y/no-static-element-interactions -- stops the bar's refocus; the controls inside are the controls */}
              <div
                data-folio-toolbar="true"
                onMouseUp={stopPropagation}
                ref={attachPopup}
              >
                {overflowBlocks.map(({ key, rows }, index) => (
                  <div
                    className={cn(
                      "flex flex-col",
                      index > 0 &&
                        "mt-1 border-t border-[var(--doc-border)] pt-1",
                    )}
                    key={key}
                  >
                    {rows.map((row) => (
                      <ToolbarRow
                        key={row.key}
                        label={row.tools[0].label}
                        tools={row.tools}
                      />
                    ))}
                  </div>
                ))}
              </div>
            </PopoverPopup>
          </Popover>
        )}
        {trackingMode && (
          <div
            className="ms-auto flex shrink-0 items-center"
            data-labelled={isLabelled}
            ref={pinnedRef}
          >
            <TrackingModePicker
              control={trackingMode}
              isLabelled={isLabelled}
              labelRef={pinnedLabelRef}
            />
          </div>
        )}
      </div>
    </PopupDirectionProvider>
  );
}

type SwatchIconProps = { color: string; Icon: typeof BaselineIcon };

/** An icon over the colour it sets now. */
const SwatchIcon = ({ color, Icon }: SwatchIconProps) => {
  const style = useMemo(() => ({ backgroundColor: color }), [color]);
  return (
    <span className="flex flex-col items-center gap-0.5">
      <Icon size={14} />
      <span className="h-[3px] w-3.5 rounded-sm" style={style} />
    </span>
  );
};
