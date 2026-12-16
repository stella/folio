/**
 * FormattingBar — clean, minimal toolbar for legal document editing.
 *
 * Controls (left to right):
 * Undo Redo | Style ▾ | [host priorityExtra] | B I U [Format Painter] | Insert |
 * Font A▾ size Color | Alignment ¶ | Lists ◁ ▷ | ⋯ More (when collapsed) |
 * [host extras: ruler, zoom, ...]
 *
 * The font/color/alignment/list group collapses behind a "⋯ More" popover
 * whenever the bar is too narrow to show it inline (measured live, not a
 * fixed breakpoint); if the rest still does not fit, `priorityExtra` follows
 * it, so the text formatting and insert controls stay in the bar. Everything
 * not shown here is still reachable via keyboard shortcuts or host app chrome.
 */

import React, {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import type { CSSProperties, ReactNode } from "react";

import {
  BaselineIcon,
  BoldIcon,
  ChevronDownIcon,
  ImageIcon,
  ItalicIcon,
  MoreHorizontalIcon,
  OmegaIcon,
  PaintbrushIcon,
  PilcrowIcon,
  Redo2Icon,
  RulerIcon,
  SeparatorHorizontalIcon,
  TableIcon,
  TableOfContentsIcon,
  UnderlineIcon,
  Undo2Icon,
} from "lucide-react";
import { useTranslations } from "use-intl";

import { isFocusInInputLike } from "@stll/folio-core/managers/editorShortcuts";
import { refuseReadOnlyKey } from "@stll/folio-core/paged-layout/readOnlyEditAttempt";
import type { ParagraphAlignment } from "@stll/folio-core/types/document";

import { cn } from "../lib/utils";
import { useFolioUI } from "../ui/folio-ui";
import type { ColorPreset } from "../ui/folio-ui";
import { containedHandler } from "../utils/contained-handler";
import { shouldClaimRightAlignmentShortcut } from "./formattingShortcutPolicy";
import {
  KeepFocusAcrossSwap,
  ReadOnlyPicker,
  ToolbarButton,
  ToolbarGroup,
  ToolbarSeparator,
} from "./toolbarPrimitives";
import type { FormattingAction, ToolbarProps } from "./toolbarPrimitives";
import { useReadOnlyGate } from "./toolbarReadOnly";
import { AlignmentButtons } from "./ui/AlignmentButtons";
import { FontPicker } from "./ui/FontPicker";
import { FontSizePicker } from "./ui/FontSizePicker";
import { createDefaultListState, ListButtons } from "./ui/ListButtons";
import { normalizeFontFamilies } from "./ui/normalizeFontFamilies";
import { StylePicker } from "./ui/StylePicker";
import { ZoomControl } from "./ui/ZoomControl";

const ICON_SIZE = 16;
/** Buffer added to the measured content width before deciding it overflows,
 * absorbing sub-pixel rounding so the collapse decision does not flap. */
const OVERFLOW_EPSILON_PX = 1;

/** Which groups the bar has moved into the "⋯ More" popover. */
type OverflowCollapse = "none" | "secondary" | "secondaryAndPriority";

const columnGapOf = (element: HTMLElement): number => {
  const gap = Number.parseFloat(getComputedStyle(element).columnGap);
  return Number.isFinite(gap) ? gap : 0;
};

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

export type FormattingBarProps = {
  children?: ReactNode;
  /** Host controls that should stay in the primary row before text formatting */
  priorityExtra?: ReactNode;
  /** Side-panel toggles (outline, comments), pinned at the end so they never overflow. */
  panelToggles?: ReactNode;
  /** Extra controls rendered inline in the center column (after formatting buttons) */
  inlineExtra?: ReactNode;
  /** Display label for the style picker when the backing document is hydrating. */
  stylePickerLabel?: string | undefined;
  /** Computed preview style for the hydrating style picker label. */
  stylePickerLabelStyle?: CSSProperties | undefined;
  inline?: boolean;
} & ToolbarProps;

export function FormattingBar(props: FormattingBarProps): React.JSX.Element {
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
    priorityExtra,
    inlineExtra,
    panelToggles,
    stylePickerLabel,
    stylePickerLabelStyle,
    inline = false,
  } = props;

  const folioUI = useFolioUI();
  const { Root: Menu, Trigger: MenuTrigger, Popup: MenuPopup } = folioUI.Menu;
  const ColorPicker = folioUI.ColorPicker;
  const t = useTranslations("folio");
  const readOnlyGate = useReadOnlyGate(readOnly);
  const gated = readOnlyGate !== null;
  const barRef = useRef<HTMLDivElement>(null);
  // `scrollRef` is the horizontally-scrollable region holding the primary
  // controls (and the secondary group when it fits inline); `primaryRef`
  // wraps only the primary controls so its natural width can be measured
  // independent of whether the secondary group is shown.
  // `secondaryRef` wraps the inline separator plus secondary group while it is
  // rendered inline. Its last-measured width is cached in `secondaryWidthRef`,
  // so the collapse decision still has a number to compare against once the
  // group moves into the overflow popover (its width is effectively constant:
  // the group is all fixed-size icon controls, no localized text driving it).
  // `priorityRef` wraps `priorityExtra` plus its separator inside `primaryRef`;
  // `priorityWidthRef` caches its width the same way. Its label can change
  // while it sits in the popover; a stale cache costs one re-collapse after it
  // returns, at which point it is measured again.
  const scrollRef = useRef<HTMLDivElement>(null);
  const primaryRef = useRef<HTMLDivElement>(null);
  const secondaryRef = useRef<HTMLDivElement>(null);
  const secondaryWidthRef = useRef(0);
  const priorityRef = useRef<HTMLDivElement>(null);
  const priorityWidthRef = useRef(0);
  const overflowObserverRef = useRef<ResizeObserver | null>(null);
  const measureOverflowRef = useRef<(() => void) | null>(null);
  const attachSecondary = useCallback((node: HTMLDivElement | null) => {
    const previous = secondaryRef.current;
    if (previous) overflowObserverRef.current?.unobserve(previous);
    secondaryRef.current = node;
    if (node) {
      overflowObserverRef.current?.observe(node);
      measureOverflowRef.current?.();
    }
  }, []);
  // Start optimistic (assume everything fits): the layout effect below
  // measures and corrects this before the first paint, so a narrow initial
  // width never flashes overflowing content.
  const [measuredCollapse, setCollapse] = useState<OverflowCollapse>("none");
  const collapse = inline ? "none" : measuredCollapse;
  const showSecondaryInline = collapse === "none";
  const showPriorityInline = collapse !== "secondaryAndPriority";
  const hasPriorityExtra = Boolean(priorityExtra);

  // Every formatting path, shortcuts included, ends here: while read-only it
  // reports the attempt instead. Controls never reach it then (they are gated).
  const handleFormat = useCallback(
    (action: FormattingAction) => {
      if (readOnlyGate) {
        readOnlyGate.onEditAttempt();
        return;
      }
      onFormat?.(action);
    },
    [readOnlyGate, onFormat],
  );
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
      requestAnimationFrame(() => onRefocusEditor?.());
    },
    [handleFormat, onRefocusEditor],
  );

  const handleFontSizeChange = useCallback(
    (sizePt: number) => {
      handleFormat({ type: "fontSize", value: sizePt });
      requestAnimationFrame(() => onRefocusEditor?.());
    },
    [handleFormat, onRefocusEditor],
  );

  const handleTextColorSelect = useCallback(
    (hex: string) => {
      handleFormat({ type: "textColor", value: { rgb: hex } });
      requestAnimationFrame(() => onRefocusEditor?.());
    },
    [handleFormat, onRefocusEditor],
  );

  const handleTextColorClear = useCallback(() => {
    handleFormat({ type: "textColor", value: { auto: true } });
    requestAnimationFrame(() => onRefocusEditor?.());
  }, [handleFormat, onRefocusEditor]);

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
      requestAnimationFrame(() => onRefocusEditor?.());
    },
    [handleFormat, onRefocusEditor],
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

  const showTableButton = showTableInsert && Boolean(onInsertTable);
  const hasInsertControls =
    Boolean(onInsertImage) ||
    showTableButton ||
    Boolean(onInsertPageBreak) ||
    Boolean(onInsertTOC) ||
    Boolean(onInsertSymbol);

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

  // Decide whether the secondary group (font, color, alignment, lists) fits
  // inline by comparing the scroll container's real available width
  // (`clientWidth`, which already accounts for host `priorityExtra` and the
  // right-side host extras taking their share of the bar) against the
  // measured natural width of the primary controls plus the secondary
  // group. This replaces a fixed bar-width breakpoint, which ignored
  // however much room `priorityExtra` actually consumed and left a gap
  // between "too narrow to fit inline" and "narrow enough to show the ⋯
  // fallback" with no affordance in between. Once the secondary group is in
  // the popover, `priorityExtra` follows it if the primary controls still
  // overflow, so B/I/U and the insert group are not scrolled out of view.
  //
  // `useLayoutEffect` (not `useEffect`) so the very first measurement, and
  // any correction it makes to the optimistic initial state, happens
  // before the browser paints, avoiding a flash of overflowing content.
  useLayoutEffect(() => {
    if (inline) return undefined;

    const scrollEl = scrollRef.current;
    const primaryEl = primaryRef.current;
    if (!scrollEl || !primaryEl) {
      return undefined;
    }

    const update = () => {
      const secondaryEl = secondaryRef.current;
      if (secondaryEl) {
        secondaryWidthRef.current = secondaryEl.offsetWidth;
      }
      const priorityEl = priorityRef.current;
      if (priorityEl) {
        priorityWidthRef.current = priorityEl.offsetWidth;
      }
      const available = scrollEl.clientWidth + OVERFLOW_EPSILON_PX;
      const primaryGap = columnGapOf(primaryEl);
      // The primary controls' width with `priorityExtra` inline, whether or
      // not it is mounted there right now.
      const primary =
        primaryEl.offsetWidth -
        (priorityEl ? priorityEl.offsetWidth + primaryGap : 0) +
        (hasPriorityExtra ? priorityWidthRef.current + primaryGap : 0);
      const required =
        primary + secondaryWidthRef.current + columnGapOf(scrollEl);
      setCollapse((current) => {
        if (required <= available) return "none";
        // `available` shrinks by the ⋯ trigger only once it renders, so
        // collapse one step at a time and decide the next on re-measure.
        if (current === "none" || !hasPriorityExtra) return "secondary";
        // Collapsed, `priorityExtra` counts its cached width, rounded apart
        // from the rest; bringing it back takes one pixel more, so that
        // rounding cannot flap the decision.
        const room =
          current === "secondary" ? available : available - OVERFLOW_EPSILON_PX;
        return primary <= room ? "secondary" : "secondaryAndPriority";
      });
    };

    const observer = new ResizeObserver(update);
    overflowObserverRef.current = observer;
    measureOverflowRef.current = update;
    update();
    observer.observe(scrollEl);
    observer.observe(primaryEl);
    if (secondaryRef.current) {
      observer.observe(secondaryRef.current);
    }

    return () => {
      observer.disconnect();
      overflowObserverRef.current = null;
      measureOverflowRef.current = null;
    };
  }, [inline, hasPriorityExtra]);

  // Each collapse step changes the room the next decision measures (the ⋯
  // trigger appears, `priorityExtra` leaves or returns), so re-measure before
  // paint. A remounted secondary group re-measures through its own ref.
  useLayoutEffect(() => {
    if (measuredCollapse === "none") return;
    measureOverflowRef.current?.();
  }, [measuredCollapse]);

  const handleBarMouseDown = useCallback((e: React.MouseEvent) => {
    if (!(e.target instanceof HTMLElement)) {
      e.preventDefault();
      return;
    }
    const target = e.target;
    if (target.tagName !== "INPUT" && target.tagName !== "SELECT") {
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
    () => (
      <div className="flex flex-col items-center gap-0">
        <BaselineIcon size={ICON_SIZE} />
        <span
          className="mt-[-2px] h-1 w-4 rounded-sm"
          style={{ backgroundColor: fontColorSwatch }}
        />
      </div>
    ),
    [fontColorSwatch],
  );
  // The picker renders this button as its own popover trigger.
  const fontColorTrigger = useMemo(
    () => (
      <ToolbarButton title={fontColorLabel} ariaLabel={fontColorLabel}>
        {fontColorIcon}
        <ChevronDownIcon size={10} />
      </ToolbarButton>
    ),
    [fontColorLabel, fontColorIcon],
  );

  const moreFormattingLabel = t("moreFormatting");
  const overflowTrigger = useMemo(
    () => (
      <button
        type="button"
        className="flex h-8 w-8 shrink-0 items-center justify-center rounded-md text-[var(--doc-text-muted)] transition-colors duration-100 hover:bg-[var(--doc-primary-light)] hover:text-[var(--doc-text)]"
        aria-label={moreFormattingLabel}
        title={moreFormattingLabel}
      />
    ),
    [moreFormattingLabel],
  );

  const secondaryControls = (
    <>
      <ToolbarGroup label={t("fontGroup")}>
        {showFontPicker && (
          <KeepFocusAcrossSwap swapped={gated}>
            <FontPicker
              value={currentFormatting.fontFamily || "Arial"}
              onChange={handleFontFamilyChange}
              fonts={fontPickerOptions}
              readOnlyGate={readOnlyGate}
              width={108}
              placeholder="Arial"
            />
          </KeepFocusAcrossSwap>
        )}
        {showFontSizePicker && (
          <KeepFocusAcrossSwap swapped={gated}>
            <FontSizePicker
              value={
                currentFormatting.fontSize !== undefined
                  ? currentFormatting.fontSize / 2
                  : undefined
              }
              onChange={handleFontSizeChange}
              readOnlyGate={readOnlyGate}
              ariaLabel={t("fontSize")}
            />
          </KeepFocusAcrossSwap>
        )}
        {showTextColorPicker && (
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
        )}
      </ToolbarGroup>

      {showAlignmentButtons && (
        <ToolbarGroup label={t("alignmentGroup")}>
          <KeepFocusAcrossSwap swapped={gated}>
            <AlignmentButtons
              value={currentFormatting.alignment || "left"}
              onChange={handleAlignmentChange}
              readOnlyGate={readOnlyGate}
            />
          </KeepFocusAcrossSwap>
          <ToolbarButton
            onClick={handleToggleDirection}
            active={currentFormatting.bidi === true}
            readOnlyGate={readOnlyGate}
            title={t("textDirection")}
            ariaLabel={t("textDirection")}
          >
            <PilcrowIcon size={ICON_SIZE} />
          </ToolbarButton>
        </ToolbarGroup>
      )}

      {showListButtons && (
        <ToolbarGroup label={t("listsGroup")}>
          <ListButtons
            listState={currentFormatting.listState || createDefaultListState()}
            onBulletList={handleBulletList}
            onNumberedList={handleNumberedList}
            onIndent={handleIndent}
            onOutdent={handleOutdent}
            readOnlyGate={readOnlyGate}
            showIndentButtons={true}
            compact
            hasIndent={(currentFormatting.indentLeft ?? 0) > 0}
          />
        </ToolbarGroup>
      )}

      {inlineExtra}
    </>
  );

  return (
    <div
      ref={barRef}
      className={cn(
        !inline &&
          "flex h-12 w-full items-center gap-0.5 overflow-hidden border-b border-[var(--doc-border)] bg-[var(--doc-page)] px-2 sm:px-4",
        className,
      )}
      style={inline ? { display: "contents", ...style } : style}
      role="toolbar"
      aria-label={t("formattingToolbar")}
      tabIndex={-1}
      data-folio-toolbar="true"
      onMouseDown={inline ? undefined : containedHandler(handleBarMouseDown)}
      onMouseUp={inline ? undefined : containedHandler(handleBarMouseUp)}
    >
      {/* Formatting controls: horizontally scrollable when the primary
          controls alone still overflow (the secondary group never scrolls —
          it either shows inline here or collapses into the ⋯ popover below). */}
      <div
        ref={scrollRef}
        className="flex min-w-0 flex-1 [scrollbar-width:none] items-center gap-0.5 overflow-x-auto overflow-y-hidden overscroll-x-contain [&::-webkit-scrollbar]:hidden"
      >
        {/* Primary controls: always in the bar except `priorityExtra`;
            wrapped so their combined natural width can be measured
            independent of the secondary group (see the layout effect
            above). */}
        <div ref={primaryRef} className="flex shrink-0 items-center gap-0.5">
          {/* Undo / Redo */}
          <ToolbarGroup className="gap-0" label={t("historyGroup")}>
            <ToolbarButton
              className="h-8 w-7 rounded-e-none disabled:opacity-[0.35] aria-disabled:opacity-[0.35]"
              onClick={handleUndo}
              disabled={!canUndo}
              readOnlyGate={readOnlyGate}
              title={t("undoShortcut")}
              ariaLabel={t("undo")}
            >
              <Undo2Icon size={ICON_SIZE} />
            </ToolbarButton>
            <ToolbarButton
              className="h-8 w-7 rounded-s-none disabled:opacity-[0.35] aria-disabled:opacity-[0.35]"
              onClick={handleRedo}
              disabled={!canRedo}
              readOnlyGate={readOnlyGate}
              title={t("redoShortcut")}
              ariaLabel={t("redo")}
            >
              <Redo2Icon size={ICON_SIZE} />
            </ToolbarButton>
          </ToolbarGroup>

          <ToolbarSeparator />

          {/* Paragraph style gallery */}
          {showStylePicker && (
            <>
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
                  width="clamp(112px, 15vw, 140px)"
                />
              </KeepFocusAcrossSwap>
              <ToolbarSeparator />
            </>
          )}

          {priorityExtra && showPriorityInline && (
            <div
              ref={priorityRef}
              className="flex shrink-0 items-center gap-0.5"
            >
              {priorityExtra}
              <ToolbarSeparator />
            </div>
          )}

          {/* Bold, Italic, Underline */}
          <ToolbarGroup label={t("textFormattingGroup")}>
            <ToolbarButton
              onClick={handleBold}
              active={currentFormatting.bold === true}
              readOnlyGate={readOnlyGate}
              title={t("boldShortcut")}
              ariaLabel={t("bold")}
            >
              <BoldIcon size={ICON_SIZE} />
            </ToolbarButton>
            <ToolbarButton
              onClick={handleItalic}
              active={currentFormatting.italic === true}
              readOnlyGate={readOnlyGate}
              title={t("italicShortcut")}
              ariaLabel={t("italic")}
            >
              <ItalicIcon size={ICON_SIZE} />
            </ToolbarButton>
            <ToolbarButton
              onClick={handleUnderline}
              active={currentFormatting.underline === true}
              readOnlyGate={readOnlyGate}
              title={t("underlineShortcut")}
              ariaLabel={t("underline")}
            >
              <UnderlineIcon size={ICON_SIZE} />
            </ToolbarButton>
            {showFormatPainter && onFormatPainter && (
              <ToolbarButton
                onClick={handleFormatPainterClick}
                onDoubleClick={handleFormatPainterDoubleClick}
                active={formatPainterActive}
                readOnlyGate={readOnlyGate}
                title={t("formatPainterShortcut")}
                ariaLabel={t("formatPainter")}
                testId="toolbar-format-painter"
              >
                <PaintbrushIcon size={ICON_SIZE} />
              </ToolbarButton>
            )}
          </ToolbarGroup>

          {/* Insert group — each control is opt-in: it renders only when its
            handler (and flag, for tables) is provided by the consumer. */}
          {hasInsertControls && (
            <>
              <ToolbarSeparator />
              <ToolbarGroup label={t("insertGroup")}>
                {onInsertImage && (
                  <ToolbarButton
                    onClick={handleInsertImage}
                    readOnlyGate={readOnlyGate}
                    title={t("insertImage")}
                    ariaLabel={t("insertImage")}
                  >
                    <ImageIcon size={ICON_SIZE} />
                  </ToolbarButton>
                )}
                {showTableButton && (
                  <ToolbarButton
                    onClick={handleInsertTable}
                    readOnlyGate={readOnlyGate}
                    title={t("insertTable")}
                    ariaLabel={t("insertTable")}
                    testId="toolbar-insert-table"
                  >
                    <TableIcon size={ICON_SIZE} />
                  </ToolbarButton>
                )}
                {onInsertPageBreak && (
                  <ToolbarButton
                    onClick={handleInsertPageBreak}
                    readOnlyGate={readOnlyGate}
                    title={t("insertPageBreak")}
                    ariaLabel={t("insertPageBreak")}
                  >
                    <SeparatorHorizontalIcon size={ICON_SIZE} />
                  </ToolbarButton>
                )}
                {onInsertTOC && (
                  <ToolbarButton
                    onClick={handleInsertTOC}
                    readOnlyGate={readOnlyGate}
                    title={t("insertTableOfContents")}
                    ariaLabel={t("insertTableOfContents")}
                  >
                    <TableOfContentsIcon size={ICON_SIZE} />
                  </ToolbarButton>
                )}
                {onInsertSymbol && (
                  <ToolbarButton
                    onClick={handleInsertSymbol}
                    readOnlyGate={readOnlyGate}
                    title={t("dialogs.insertSymbol.title")}
                    ariaLabel={t("dialogs.insertSymbol.title")}
                  >
                    <OmegaIcon size={ICON_SIZE} />
                  </ToolbarButton>
                )}
              </ToolbarGroup>
            </>
          )}
        </div>

        {showSecondaryInline && (
          <div
            ref={attachSecondary}
            className="flex shrink-0 items-center gap-0.5"
          >
            <ToolbarSeparator />
            <div className="flex shrink-0 items-center gap-0.5">
              {secondaryControls}
            </div>
          </div>
        )}
      </div>

      {/* Overflow trigger for the secondary (font, color, alignment, lists)
          group, and for `priorityExtra` once that collapses too: a sibling
          of the scrollable region above, not a child of it, so it is pinned
          in place and can never be scrolled out of view. Rendered only when
          that group has been measured to not fit inline. */}
      {!showSecondaryInline && (
        <>
          <ToolbarSeparator />
          <Menu>
            <MenuTrigger render={overflowTrigger}>
              <MoreHorizontalIcon size={ICON_SIZE} />
            </MenuTrigger>
            <MenuPopup
              align="end"
              className="max-w-[min(520px,calc(100vw-24px))]"
            >
              <div className="flex w-[min(480px,calc(100vw-48px))] flex-wrap items-center gap-1 p-1">
                {priorityExtra && !showPriorityInline && (
                  <>
                    {priorityExtra}
                    <ToolbarSeparator />
                  </>
                )}
                {secondaryControls}
              </div>
            </MenuPopup>
          </Menu>
        </>
      )}

      {/* Host extras (zoom, track changes, etc.) */}
      <div className="ms-auto flex shrink-0 items-center gap-1">
        {panelToggles}
        {onToggleRuler && (
          <ToolbarGroup label={t("viewGroup")}>
            <ToolbarButton
              active={rulerVisible}
              onClick={onToggleRuler}
              title={t("ruler.toggle")}
              ariaLabel={t("ruler.toggle")}
              testId="toolbar-toggle-ruler"
            >
              <RulerIcon size={ICON_SIZE} />
            </ToolbarButton>
          </ToolbarGroup>
        )}
        {showZoomControl !== false &&
          zoom !== undefined &&
          onZoomChange !== undefined && (
            <ToolbarGroup label={t("zoomGroup")}>
              <ZoomControl value={zoom} onChange={onZoomChange} compact />
            </ToolbarGroup>
          )}
        {children}
      </div>
    </div>
  );
}
