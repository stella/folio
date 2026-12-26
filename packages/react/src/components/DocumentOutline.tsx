/**
 * Document outline for the docx editor.
 *
 * Owns the outline's chrome (the column, rail or opened track, its header and
 * toggles) and the editor-specific data: heading positions over the full
 * document size (the paged editor virtualises pages). The active heading is
 * tracked once by the editor (`useActiveHeading`) and passed in, so every
 * surface marks the same one. The list of headings itself comes from the
 * injected OutlineRail (the consumer's design system, or folio's minimal
 * default), told which presentation it fills.
 *
 * The editor decides the surface from the width it has (see
 * `@stll/folio-core/panel-layout`): a `column` beside the page, a `rail` of heading ticks,
 * or an explicitly opened, width-clamped track beside the document.
 */

import type React from "react";
import { type RefObject, Suspense, useCallback, useMemo, useRef } from "react";

import { useTranslations } from "use-intl";

import { PANEL_METRICS } from "@stll/folio-core/panel-layout";
import type { HeadingInfo } from "@stll/folio-core/utils/headingCollector";
import type { OutlineDepth } from "@stll/folio-core/utils/outlineDepth";

import { type OutlineItem, useFolioUI } from "../ui/folio-ui";
import { FolioOutlineRail } from "../ui/folio-ui-context";
import { PanelLeftOpenIcon, XIcon } from "./editorIcons";
import { useDrawerFocus } from "./panelDrawer";

/** Where the outline sits: a column, a tick rail, or an opened in-flow panel. */
export type DocumentOutlineSurface = "column" | "expanded" | "rail";

const SURFACE_WIDTH = {
  column: PANEL_METRICS.outlineColumnWidth,
  rail: PANEL_METRICS.outlineRailWidth,
  expanded: PANEL_METRICS.outlineColumnWidth,
} as const satisfies Record<DocumentOutlineSurface, number>;

export type DocumentOutlineProps = {
  headings: HeadingInfo[];
  available: boolean;
  outlineDepth: OutlineDepth;
  onOutlineDepthChange: (depth: OutlineDepth) => void;
  scrollContainerRef: RefObject<HTMLDivElement | null>;
  /** Total ProseMirror document content size — drives proportional tick
   *  placement when pages are virtualised. */
  docSize: number;
  /** The heading the reader is in (its `id`). */
  activeId: string | null;
  onJump: (heading: HeadingInfo) => void;
  surface: DocumentOutlineSurface;
  /** Rail: whether the full outline is open. */
  expanded?: boolean;
  /** Rail: open the full outline. */
  onExpand?: () => void;
  /** Close the opened outline (after a jump, Escape, or the close button). */
  onClose?: () => void;
  width?: number;
};

const DEPTH_TRIGGER_STYLE = { width: "auto", height: 28 } as const;

type OutlineDepthSelectProps = {
  depth: OutlineDepth;
  onDepthChange: (depth: OutlineDepth) => void;
};

/** Which heading levels the outline lists. The value says so by itself, so
 *  the name is there for assistive technology only. */
const OutlineDepthSelect = ({
  depth,
  onDepthChange,
}: OutlineDepthSelectProps) => {
  const t = useTranslations("folio");
  const {
    Root: Select,
    Trigger: SelectTrigger,
    Value: SelectValue,
    Popup: SelectPopup,
    Item: SelectItem,
  } = useFolioUI().Select;
  const choices = [
    { depth: 2, label: t("editor.outlineDepthTwo") },
    { depth: 3, label: t("editor.outlineDepthThree") },
    { depth: "all", label: t("editor.outlineDepthAll") },
  ] as const satisfies readonly { depth: OutlineDepth; label: string }[];
  const handleValueChange = useCallback(
    (value: string | null) => {
      if (value === "all") onDepthChange("all");
      else if (value !== null) onDepthChange(value === "3" ? 3 : 2);
    },
    [onDepthChange],
  );
  return (
    <Select onValueChange={handleValueChange} value={String(depth)}>
      <SelectTrigger
        aria-label={t("editor.outlineDepthLabel")}
        className="ms-auto min-h-0 min-w-0 border-transparent bg-transparent text-xs text-[var(--doc-text)] shadow-none hover:bg-[var(--doc-primary-light)] data-[pressed]:bg-[var(--doc-primary-light)]"
        size="sm"
        style={DEPTH_TRIGGER_STYLE}
      >
        <SelectValue>
          {choices.find((choice) => choice.depth === depth)?.label}
        </SelectValue>
      </SelectTrigger>
      <SelectPopup>
        {choices.map((choice) => (
          <SelectItem key={choice.depth} value={String(choice.depth)}>
            {choice.label}
          </SelectItem>
        ))}
      </SelectPopup>
    </Select>
  );
};

export const DocumentOutline: React.FC<DocumentOutlineProps> = ({
  headings,
  available,
  outlineDepth,
  onOutlineDepthChange,
  scrollContainerRef,
  docSize,
  activeId,
  onJump,
  surface,
  expanded,
  onExpand,
  onClose,
  width: widthOverride,
}) => {
  const t = useTranslations("folio");
  const navRef = useRef<HTMLElement>(null);
  const expandButtonRef = useRef<HTMLButtonElement>(null);
  const returnFocusTarget = useCallback(() => expandButtonRef.current, []);
  useDrawerFocus({
    container: navRef,
    onClose: surface === "expanded" && onClose ? onClose : null,
    returnFocusTarget,
  });
  const controlMinimumStyle = {
    minWidth: PANEL_METRICS.controlMinimumSize,
    minHeight: PANEL_METRICS.controlMinimumSize,
  };

  const items = useMemo<OutlineItem[]>(
    () =>
      headings.map((heading) => {
        const item: OutlineItem = {
          id: heading.id,
          label: heading.text,
          level: heading.level,
        };
        if (typeof heading.pageNumber === "number") {
          item.meta = String(heading.pageNumber);
        }
        return item;
      }),
    [headings],
  );

  const pctById = useMemo(() => {
    const map = new Map<string, number>();
    if (docSize > 0) {
      for (const heading of headings) {
        map.set(
          heading.id,
          Math.min(99, Math.max(1, (heading.pmPos / docSize) * 100)),
        );
      }
    }
    return map;
  }, [headings, docSize]);

  const handleJump = useCallback(
    (id: string) => {
      const heading = headings.find((candidate) => candidate.id === id);
      if (!heading) {
        return;
      }
      onJump(heading);
      if (surface === "expanded") {
        onClose?.();
      }
    },
    [headings, onClose, onJump, surface],
  );

  const resolvePct = useCallback(
    (id: string) => pctById.get(id) ?? null,
    [pctById],
  );

  if (!available) {
    return null;
  }

  const outlineLabel = t("editor.showDocumentOutline");
  const width = widthOverride ?? SURFACE_WIDTH[surface];
  const rail = (
    <FolioOutlineRail
      activeId={activeId}
      ariaLabel={outlineLabel}
      items={items}
      onJump={handleJump}
      panelWidth={width}
      presentation={surface === "rail" ? "rail" : "panel"}
      resolvePct={resolvePct}
      scrollContainerRef={scrollContainerRef}
      topOffset={0}
    />
  );

  if (surface === "rail") {
    return (
      <nav
        aria-label={outlineLabel}
        className="folio-outline folio-outline--rail"
        data-testid="folio-outline"
        data-folio-outline-surface="rail"
        style={{ width }}
      >
        <button
          ref={expandButtonRef}
          aria-expanded={expanded ?? false}
          aria-label={outlineLabel}
          className="folio-outline-icon-button"
          data-testid="folio-outline-expand"
          onClick={onExpand}
          style={controlMinimumStyle}
          title={outlineLabel}
          type="button"
        >
          <PanelLeftOpenIcon aria-hidden="true" size={16} />
        </button>
        {rail}
      </nav>
    );
  }

  return (
    <nav
      ref={navRef}
      aria-label={outlineLabel}
      className={`folio-outline folio-outline--${surface === "expanded" ? "column" : surface}`}
      data-testid="folio-outline"
      data-folio-outline-surface={surface}
      style={{ width }}
    >
      <div className="folio-outline-header">
        <div className="folio-outline-heading-row">
          <span className="folio-outline-title">
            {t("editor.outlineTitle")}
          </span>
          {/* The default select loads on first use; the outline, and the
              editor around it, must not wait for it. */}
          <Suspense fallback={null}>
            <OutlineDepthSelect
              depth={outlineDepth}
              onDepthChange={onOutlineDepthChange}
            />
          </Suspense>
          {surface === "expanded" && onClose && (
            <button
              aria-label={t("common.closeDialog")}
              className="folio-outline-icon-button"
              onClick={onClose}
              style={controlMinimumStyle}
              title={t("common.closeDialog")}
              type="button"
            >
              <XIcon aria-hidden="true" size={16} />
            </button>
          )}
        </div>
      </div>
      {rail}
    </nav>
  );
};
