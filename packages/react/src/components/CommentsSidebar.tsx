/**
 * Comments Sidebar
 *
 * Floating cards positioned relative to their anchored text in the document.
 * Cards appear at the Y position of their corresponding text.
 * Clicking a card expands it to show reply input and action buttons.
 *
 * Tracked changes are rendered purely inline (Word-style) and do not appear
 * in this sidebar.
 */
import React, {
  useCallback,
  useContext,
  useEffect,
  useEffectEvent,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";

import { useLocale, useTranslations } from "use-intl";

import { TOOLBAR_INSET } from "@stll/folio-core/controller/observeToolbarOverlay";
import { commentThreads } from "@stll/folio-core/docx/commentThreads";
import {
  getEditorScrollInset,
  getEditorViewport,
  scrollEditorTo,
} from "@stll/folio-core/paged-layout/editorScrollRoot";
import { PANEL_METRICS } from "@stll/folio-core/panel-layout";
import { indexCommentAnchors } from "@stll/folio-core/render-dom/commentAnchorAttributes";
import type { Comment } from "@stll/folio-core/types/content";
import { closestHtmlElement } from "@stll/folio-core/utils/domGuards";
import { getFindParagraphText } from "@stll/folio-core/utils/findReplace";
import { paintedScale } from "@stll/folio-core/utils/paintedScale";
import { sliceText } from "@stll/folio-core/utils/sliceText";

import type { FolioCommentComposerInputProps } from "../ui/folio-ui";
import { FolioUIOverridesContext } from "../ui/folio-ui-context";
import { containedHandler } from "../utils/contained-handler";
import { CheckIcon, MoreVerticalIcon } from "./editorIcons";
import { useDrawerFocus } from "./panelDrawer";

const renderCommentText = (comment: Comment) =>
  comment.content.map((paragraph, index) => (
    <span
      key={index}
      data-find-comment-id={comment.id}
      data-find-comment-paragraph={index}
    >
      {getFindParagraphText(paragraph)}
    </span>
  ));

function formatDate(dateStr: string | undefined, locale: string): string {
  if (!dateStr) {
    return "";
  }
  const d = new Date(dateStr);
  if (Number.isNaN(d.getTime())) {
    return dateStr;
  }
  return new Intl.DateTimeFormat(locale, {
    hour: "numeric",
    minute: "2-digit",
    month: "short",
    day: "numeric",
  }).format(d);
}

function getInitials(name: string): string {
  const initials = name
    .split(/\s+/u)
    .map((word) => sliceText({ text: word, units: "graphemes", end: 1 }))
    .join("")
    .toUpperCase();
  return sliceText({ text: initials, units: "graphemes", end: 2 });
}

// Kibana-style avatar colors — deterministic per author name
const AVATAR_COLORS = [
  "#6DCCB1", // teal
  "#79AAD9", // blue
  "#EE789D", // pink
  "#A987D1", // purple
  "#E6A85F", // orange
  "#F2CC8F", // gold
  "#68B3A2", // seafoam
  "#B07AA1", // mauve
  "#59A14F", // green
  "#FF9DA7", // salmon
  "#E15759", // red
  "#76B7B2", // cyan
];

function getAvatarColor(name: string): string {
  let hash = 0;
  for (let i = 0; i < name.length; i++) {
    // oxlint-disable-next-line eslint/no-bitwise -- intentional bitwise operation
    hash = (name.codePointAt(i) ?? 0) + ((hash << 5) - hash);
  }
  // SAFETY: modulo guarantees index is within bounds
  return AVATAR_COLORS[Math.abs(hash) % AVATAR_COLORS.length]!;
}

export type TrackedChangeEntry = {
  type: "insertion" | "deletion";
  text: string;
  author: string;
  date?: string;
  from: number;
  to: number;
  revisionId: number;
};

export type CommentsSidebarProps = {
  comments: Comment[];
  activeCommentId: number | null;
  onCommentClick: (commentId: number | null) => void;
  onCommentReply?: (commentId: number, text: string) => boolean | undefined;
  onCommentResolve?: (commentId: number) => void;
  onCommentDelete?: (commentId: number) => void;
  onAddComment?: (text: string) => boolean | undefined;
  onCancelAddComment?: () => void;
  onAcceptChange?: (from: number, to: number) => void;
  onRejectChange?: (from: number, to: number) => void;
  onTrackedChangeReply?: (revisionId: number, text: string) => void;
  topOffset?: number;
  showResolved?: boolean;
  isAddingComment?: boolean;
  /** Y position (relative to scroll container) for the new comment input */
  addCommentYPosition?: number | null;
  /** Page width in pixels — used to position sidebar next to page edge */
  pageWidth?: number;
  /**
   * The zoom the pages are shown at. A zoom moves the anchors on screen
   * without resizing or scrolling anything the cards watch, so the cards
   * measure their anchors again when it changes.
   */
  zoom: number;
  /**
   * Where the column starts in the scroll content, from the panel layout's
   * numbers; null until the layout knows its width.
   */
  columnStart?: number | null;
  /**
   * The editor's scroll container, for DOM position queries. An element, not
   * a ref: the column measures again, and watches its size, once it mounts.
   */
  scrollContainer?: HTMLDivElement | null;
  /** Pre-computed Y positions from layout engine (keys: "comment-{id}") */
  anchorPositions?: Map<string, number>;
  /**
   * `column`: beside the page, in the gutter the editor reserved for it.
   * `drawer`: over the page at the viewport's end edge, on its own surface.
   */
  surface?: "column" | "drawer";
  /** Drawer only: close it (Escape, or a press outside it). */
  onDismiss?: () => void;
};

export const SIDEBAR_WIDTH: 280 = PANEL_METRICS.commentsWidth;

/** A drawer is a surface of its own over the page; a column is transparent. */
const DRAWER_SURFACE_STYLE: React.CSSProperties = {
  boxSizing: "border-box",
  paddingInline: PANEL_METRICS.commentsGap,
  // Opaque: the canvas tint laid over the page colour.
  background: "var(--doc-canvas-surface)",
  borderInlineStart: "1px solid var(--doc-border)",
  boxShadow: "0 8px 28px var(--doc-shadow-md)",
  outline: "none",
};

const COLUMN_SURFACE_STYLE: React.CSSProperties = {
  backgroundColor: "transparent",
};

// Minimum gap between stacked cards to avoid overlap
const MIN_CARD_GAP = 6;
const DEFAULT_CARD_HEIGHT = 64;
const DEFAULT_INPUT_HEIGHT = 104;

function arePositionMapsEqual(
  a: Map<string, number>,
  b: Map<string, number>,
): boolean {
  if (a.size !== b.size) {
    return false;
  }
  for (const [key, value] of b) {
    if (a.get(key) !== value) {
      return false;
    }
  }
  return true;
}

// Static styles hoisted out of component to avoid recreating on each render
const ICON_BUTTON_STYLE: React.CSSProperties = {
  background: "none",
  border: "none",
  cursor: "pointer",
  padding: 4,
  color: "var(--doc-text-muted)",
  display: "flex",
  borderRadius: "50%",
};

const CANCEL_BUTTON_STYLE: React.CSSProperties = {
  minHeight: 28,
  padding: "5px 10px",
  fontSize: 12,
  border: "1px solid transparent",
  borderRadius: 6,
  background: "transparent",
  color: "var(--muted-foreground, var(--doc-text-muted))",
  cursor: "pointer",
  fontWeight: 500,
  fontFamily: "inherit",
};

type CommentComposerSlotProps = FolioCommentComposerInputProps & {
  component: React.ComponentType<FolioCommentComposerInputProps>;
};

/**
 * Renders the host's composer input. Keys stay inside it, whether or not the
 * host forwards them, so Escape in a host picker cannot close the drawer. A
 * key the host has consumed neither submits nor cancels.
 */
const CommentComposerSlot = ({
  component: Component,
  onKeyDown,
  ...props
}: CommentComposerSlotProps) => {
  const handleKeyDown = useCallback(
    (event: React.KeyboardEvent<HTMLInputElement | HTMLTextAreaElement>) => {
      if (!event.defaultPrevented) {
        onKeyDown(event);
      }
    },
    [onKeyDown],
  );
  return (
    <div role="presentation" onKeyDown={(event) => event.stopPropagation()}>
      <Component {...props} onKeyDown={handleKeyDown} />
    </div>
  );
};

export const CommentsSidebar: React.FC<CommentsSidebarProps> = ({
  comments,
  onCommentClick,
  activeCommentId,
  onCommentReply,
  onCommentResolve,
  onCommentDelete,
  onAddComment,
  onCancelAddComment,
  onAcceptChange: _onAcceptChange,
  onRejectChange: _onRejectChange,
  onTrackedChangeReply: _onTrackedChangeReply,
  topOffset = 0,
  showResolved = false,
  isAddingComment = false,
  addCommentYPosition = null,
  pageWidth = 816,
  zoom,
  columnStart = null,
  scrollContainer,
  anchorPositions,
  surface = "column",
  onDismiss,
}) => {
  const t = useTranslations("folio");
  const locale = useLocale();
  const [replyingTo, setReplyingTo] = useState<number | null>(null);
  const [replyText, setReplyText] = useState("");
  const [newCommentText, setNewCommentText] = useState("");
  const expandedCard =
    activeCommentId === null ? null : `comment-${activeCommentId}`;
  const [menuOpenFor, setMenuOpenFor] = useState<string | null>(null);
  const [{ positions: cardPositions, knownCards }, setCardGeometry] = useState(
    () => ({
      positions: new Map<string, number>(),
      knownCards: new Set<string>(),
    }),
  );
  const [measuredLeft, setMeasuredLeft] = useState<number | null>(null);
  const [initialPositionsDone, setInitialPositionsDone] = useState(false);
  const lastKnownCardPositionsRef = useRef<Map<string, number>>(new Map());
  const sidebarRef = useRef<HTMLDivElement>(null);
  const cardRefs = useRef<Map<string, HTMLDivElement>>(new Map());
  const isDrawer = surface === "drawer";
  const [drawerBox, setDrawerBox] = useState<{
    top: number;
    width: number;
    height: number;
  }>({
    top: 0,
    width: PANEL_METRICS.drawerWidth,
    height: 0,
  });
  useDrawerFocus({
    container: sidebarRef,
    onClose: isDrawer && onDismiss ? onDismiss : null,
    initial: "container",
  });

  const CommentComposerInput = useContext(
    FolioUIOverridesContext,
  )?.CommentComposerInput;
  const commentField = useComposerField();
  const replyField = useComposerField();
  // useDrawerFocus moves focus to the drawer as it opens, after the field has
  // mounted. This effect follows it and returns focus to the field.
  const drawerActive = isDrawer && onDismiss !== undefined;
  const refocusComposer = useEffectEvent((_drawerActive: boolean) => {
    const reply = replyField.ref.current;
    const field = reply?.isConnected ? reply : commentField.ref.current;
    if (field?.isConnected) field.focus({ preventScroll: true });
  });
  useEffect(() => {
    refocusComposer(drawerActive);
  }, [drawerActive]);

  // A column's start is computed from the layout (columnStart); only a
  // drawer, pinned to the visible viewport, is measured.
  const updateSidebarLeft = useCallback(() => {
    const scrollEl = scrollContainer;
    const sidebarEl = sidebarRef.current;
    const offsetParentRaw = sidebarEl?.offsetParent;
    const offsetParent =
      offsetParentRaw instanceof HTMLElement ? offsetParentRaw : null;

    if (!isDrawer || !scrollEl || !offsetParent) {
      setMeasuredLeft(null);
      return;
    }

    const parentRect = offsetParent.getBoundingClientRect();
    // DOM rectangles include CSS zoom and transforms; style.left uses the
    // offset parent's unscaled CSS pixels. Keep every measured X in that space.
    const parentScale = offsetParent.clientWidth
      ? parentRect.width / offsetParent.clientWidth
      : 1;
    const parentX = (viewportX: number) =>
      (viewportX - parentRect.left) / parentScale;
    // Pinned to the end edge of the visible viewport, whatever the scroll,
    // and reaching up over the sticky ruler to the top of the scroll content.
    const scrollRect = scrollEl.getBoundingClientRect();
    const inset = getEditorScrollInset(scrollEl);
    const top =
      inset -
      Math.round(
        (parentRect.top - scrollRect.top) / parentScale + scrollEl.scrollTop,
      );
    const width = Math.min(
      PANEL_METRICS.drawerWidth,
      scrollEl.clientWidth - 16,
    );
    const height = getEditorViewport(scrollEl).height;
    const scrollScale = scrollEl.offsetWidth
      ? scrollRect.width / scrollEl.offsetWidth
      : parentScale;
    const viewportEnd = scrollRect.left + scrollEl.clientWidth * scrollScale;
    setDrawerBox((box) =>
      box.top === top && box.width === width && box.height === height
        ? box
        : { top, width, height },
    );
    setMeasuredLeft(parentX(viewportEnd) - width);
  }, [scrollContainer, isDrawer]);

  const measureSidebarCommit = useEffectEvent(
    (
      _layout: {
        pageWidth: number;
        isAddingComment: boolean;
        commentCount: number;
      },
      measure: () => void,
    ) => measure(),
  );
  useLayoutEffect(() => {
    measureSidebarCommit(
      { pageWidth, isAddingComment, commentCount: comments.length },
      updateSidebarLeft,
    );
  }, [updateSidebarLeft, pageWidth, isAddingComment, comments.length]);

  useEffect(() => {
    const scrollEl = scrollContainer;
    if (!scrollEl) {
      return;
    }

    const resizeObserver = new ResizeObserver(updateSidebarLeft);
    resizeObserver.observe(scrollEl);

    const handleScroll = () => updateSidebarLeft();
    scrollEl.addEventListener("scroll", handleScroll, { passive: true });
    window.addEventListener("resize", handleScroll);

    return () => {
      resizeObserver.disconnect();
      scrollEl.removeEventListener("scroll", handleScroll);
      window.removeEventListener("resize", handleScroll);
    };
  }, [scrollContainer, updateSidebarLeft]);

  const { roots, repliesByThread } = useMemo(
    () => commentThreads(comments),
    [comments],
  );
  const visibleComments = useMemo(
    () => roots.filter(({ done }) => !done || showResolved),
    [roots, showResolved],
  );

  const getReplies = (commentId: number) =>
    repliesByThread.get(commentId) ?? [];

  // Where the sidebar's offset parent starts in the scroll content: the
  // sidebar's own top less its offset in that parent. Cards are placed in it,
  // so every target is a place in it: the layout's anchor positions, once
  // scaled, already are; a painted anchor and the new-comment input are
  // measured in the scroll content, which starts higher, above the ruler. Null
  // before the sidebar mounts.
  const sidebarOrigin = useCallback((scrollEl: HTMLElement): number | null => {
    const sidebar = sidebarRef.current;
    if (!sidebar) {
      return null;
    }
    return (
      sidebar.getBoundingClientRect().top -
      sidebar.offsetTop -
      scrollEl.getBoundingClientRect().top +
      scrollEl.scrollTop
    );
  }, []);

  // Find Y positions for comment/change anchors.
  // Prefer rendered anchors; layout positions cover virtualized pages.
  const updateCardPositions = useCallback(() => {
    const container = scrollContainer;
    if (!container) {
      return;
    }

    const pagesEl = container.querySelector(".paged-editor__pages");
    if (!pagesEl) {
      return;
    }

    const origin = sidebarOrigin(container);
    if (origin === null) {
      return;
    }
    // The layout's anchor positions are unzoomed layout pixels from the top of
    // the zoomed viewport; a painted anchor is measured on screen. The scale
    // the pages are painted at takes the layout's into screen pixels. With no
    // page painted there is no scale, and no place from the layout.
    const scale =
      pagesEl instanceof HTMLElement ? paintedScale(pagesEl) : undefined;
    const containerRect = container.getBoundingClientRect();
    const scrollTop = container.scrollTop;
    const positions: { id: string; targetY: number; height: number }[] = [];
    const pushPosition = (id: string, targetY: number, height: number) => {
      lastKnownCardPositionsRef.current.set(id, targetY);
      positions.push({ id, targetY, height });
    };

    // Find comment positions. Prefer the rendered highlight span when present,
    // because it is the same element the user sees in the document. The
    // layout-computed map is the fallback for virtualized/non-rendered pages.
    // Index all painted anchors in one pass (matching the Vue sidebar) rather
    // than running one querySelector per visible comment on every scroll frame.
    const commentAnchors = indexCommentAnchors(pagesEl);
    for (const comment of visibleComments) {
      const cardId = `comment-${comment.id}`;
      // Matches a run whose range overlaps another's too, so a comment nested
      // inside a wider one still anchors to where its own range starts.
      const el = commentAnchors.get(String(comment.id));
      if (el) {
        const rect = el.getBoundingClientRect();
        pushPosition(
          cardId,
          rect.top - containerRect.top + scrollTop - origin,
          cardRefs.current.get(cardId)?.offsetHeight || DEFAULT_CARD_HEIGHT,
        );
        continue;
      }

      const layoutY = anchorPositions?.get(cardId);
      if (layoutY !== undefined && scale !== undefined) {
        pushPosition(
          cardId,
          layoutY * scale,
          cardRefs.current.get(cardId)?.offsetHeight || DEFAULT_CARD_HEIGHT,
        );
        continue;
      }

      const lastKnownY = lastKnownCardPositionsRef.current.get(cardId);
      if (lastKnownY !== undefined && activeCommentId === comment.id) {
        positions.push({
          id: cardId,
          targetY: lastKnownY,
          height:
            cardRefs.current.get(cardId)?.offsetHeight || DEFAULT_CARD_HEIGHT,
        });
        continue;
      }

      const newCommentY =
        lastKnownCardPositionsRef.current.get("new-comment-input");
      if (activeCommentId === comment.id && newCommentY !== undefined) {
        pushPosition(
          cardId,
          newCommentY,
          cardRefs.current.get(cardId)?.offsetHeight || DEFAULT_CARD_HEIGHT,
        );
        continue;
      }
    }

    // Include the "add comment" input box in the layout if it has a Y position
    if (isAddingComment && addCommentYPosition !== null) {
      const inputY = addCommentYPosition - origin;
      positions.push({
        id: "new-comment-input",
        targetY: inputY,
        height:
          cardRefs.current.get("new-comment-input")?.offsetHeight ||
          DEFAULT_INPUT_HEIGHT,
      });
      lastKnownCardPositionsRef.current.set("new-comment-input", inputY);
    }

    // Sort by target Y and resolve overlaps
    positions.sort((a, b) => a.targetY - b.targetY);
    const resolvedPositions = new Map<string, number>();
    let lastBottom = 0;

    for (const pos of positions) {
      const y = Math.max(pos.targetY, lastBottom + MIN_CARD_GAP);
      resolvedPositions.set(pos.id, y);
      lastBottom = y + pos.height;
    }

    setCardGeometry((previous) => {
      if (arePositionMapsEqual(previous.positions, resolvedPositions))
        return previous;
      // First positions fade in; later snapshots animate already positioned cards.
      const nextKnownCards = new Set(previous.knownCards);
      for (const cardId of previous.positions.keys())
        nextKnownCards.add(cardId);
      return { positions: resolvedPositions, knownCards: nextKnownCards };
    });

    const visiblePositionIds = new Set(resolvedPositions.keys());
    for (const key of lastKnownCardPositionsRef.current.keys()) {
      if (!visiblePositionIds.has(key) && key !== "new-comment-input") {
        lastKnownCardPositionsRef.current.delete(key);
      }
    }
  }, [
    visibleComments,
    scrollContainer,
    sidebarOrigin,
    isAddingComment,
    addCommentYPosition,
    anchorPositions,
    activeCommentId,
  ]);

  // Listen for clicks on comment/change elements in the document body → expand the sidebar card
  useEffect(() => {
    const container = scrollContainer;
    if (!container) {
      return;
    }

    const pagesEl = container.querySelector(".paged-editor__pages");
    if (!pagesEl) {
      return;
    }

    const handleDocClick = (e: MouseEvent) => {
      const target = e.target;
      if (!(target instanceof Element)) {
        return;
      }

      // Clicks inside the sidebar itself are handled by card onClick — ignore here
      if (sidebarRef.current?.contains(target)) {
        return;
      }

      // Clicks inside the pages area — check for comment highlights
      if (pagesEl.contains(target)) {
        const commentEl = closestHtmlElement(target, "[data-comment-id]");
        if (commentEl?.dataset["commentId"]) {
          onCommentClick(Number(commentEl.dataset["commentId"]));
          return;
        }
      }

      // Click on grey area or anywhere else outside sidebar/highlights → collapse
      onCommentClick(null);
      setMenuOpenFor(null);
    };

    container.addEventListener("click", handleDocClick);
    return () => container.removeEventListener("click", handleDocClick);
  }, [scrollContainer, onCommentClick]);

  // Update positions on mount, resize, and when comments/changes list changes.
  // We do NOT use a MutationObserver — it caused feedback loops because the sidebar
  // cards (which have data-comment-id) live inside the same scroll container.
  useEffect(() => {
    const container = scrollContainer;
    if (!container) {
      return;
    }

    // Calculate positions after a short delay to let the layout-painter render.
    // Run twice: once quickly for existing elements, once delayed for new marks.
    const timerQuick = setTimeout(updateCardPositions, 50);
    const timerFull = setTimeout(() => {
      updateCardPositions();
      setInitialPositionsDone(true);
    }, 400);

    const resizeObserver = new ResizeObserver(() => {
      requestAnimationFrame(updateCardPositions);
    });
    resizeObserver.observe(container);

    return () => {
      clearTimeout(timerQuick);
      clearTimeout(timerFull);
      resizeObserver.disconnect();
    };
  }, [updateCardPositions, scrollContainer]);

  // Keep sidebar cards aligned while scrolling. This matters when page
  // virtualization swaps rendered anchors, and the map equality guard above
  // keeps the common precomputed-anchor path from rerendering on every tick.
  useEffect(() => {
    const container = scrollContainer;
    if (!container) {
      return;
    }

    let rafId: number | null = null;
    const scheduleUpdate = () => {
      if (rafId !== null) {
        return;
      }
      rafId = requestAnimationFrame(() => {
        rafId = null;
        updateCardPositions();
      });
    };

    container.addEventListener("scroll", scheduleUpdate, { passive: true });
    return () => {
      if (rafId !== null) {
        cancelAnimationFrame(rafId);
      }
      container.removeEventListener("scroll", scheduleUpdate);
    };
  }, [scrollContainer, updateCardPositions]);

  // Recalculate positions after a card expand/collapse, an add-comment toggle
  // or a zoom.
  const measureCardsCommit = useEffectEvent(
    (
      _layout: {
        expandedCard: string | null;
        isAddingComment: boolean;
        zoom: number;
      },
      measure: () => void,
    ) => {
      const raf = requestAnimationFrame(measure);
      return () => cancelAnimationFrame(raf);
    },
  );
  useEffect(
    () =>
      measureCardsCommit(
        { expandedCard, isAddingComment, zoom },
        updateCardPositions,
      ),
    [expandedCard, isAddingComment, zoom, updateCardPositions],
  );

  // Watch the expanded card for size changes (reply textarea appearing, text wrapping, etc.)
  // and the add-comment input for the same. Fires when their actual rendered size changes.
  useEffect(() => {
    const targets: HTMLElement[] = [];
    if (expandedCard) {
      const el = cardRefs.current.get(expandedCard);
      if (el) {
        targets.push(el);
      }
    }
    const addEl = cardRefs.current.get("new-comment-input");
    if (addEl) {
      targets.push(addEl);
    }
    if (targets.length === 0) {
      return;
    }

    let rafId: number;
    const observer = new ResizeObserver(() => {
      cancelAnimationFrame(rafId);
      rafId = requestAnimationFrame(updateCardPositions);
    });
    for (const el of targets) {
      observer.observe(el);
    }
    return () => {
      cancelAnimationFrame(rafId);
      observer.disconnect();
    };
  }, [expandedCard, updateCardPositions]);

  const handleNewCommentSubmit = useCallback(() => {
    if (newCommentText.trim()) {
      const submitted = onAddComment?.(newCommentText.trim());
      if (submitted !== false) {
        setNewCommentText("");
      }
    }
  }, [newCommentText, onAddComment]);

  const handleNewCommentKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      e.stopPropagation();
      if (e.nativeEvent.isComposing) {
        return;
      }
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        handleNewCommentSubmit();
      }
      if (e.key === "Escape") {
        onCancelAddComment?.();
        setNewCommentText("");
      }
    },
    [handleNewCommentSubmit, onCancelAddComment],
  );

  const closeReply = useCallback(() => {
    setReplyingTo(null);
    setReplyText("");
  }, []);

  const submitReply = useCallback(() => {
    if (replyingTo !== null && replyText.trim()) {
      if (onCommentReply?.(replyingTo, replyText.trim()) === false) return;
    }
    closeReply();
  }, [replyingTo, replyText, onCommentReply, closeReply]);

  const handleReplyKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      e.stopPropagation();
      if (e.nativeEvent.isComposing) {
        return;
      }
      if (e.key === "Enter") {
        e.preventDefault();
        submitReply();
      }
      if (e.key === "Escape") {
        closeReply();
      }
    },
    [submitReply, closeReply],
  );

  const handleCardClick = (cardId: string, commentId: number) => {
    const nextExpandedCard = expandedCard === cardId ? null : cardId;
    setMenuOpenFor(null);
    onCommentClick(nextExpandedCard === null ? null : commentId);
    if (isDrawer && nextExpandedCard !== null) {
      revealAnchor(cardId);
    }
  };

  /** The layout's anchor position of a card, in screen pixels. */
  const layoutPlace = (scrollEl: HTMLElement, cardId: string) => {
    const layoutY = anchorPositions?.get(cardId);
    const pagesEl = scrollEl.querySelector(".paged-editor__pages");
    const scale =
      pagesEl instanceof HTMLElement ? paintedScale(pagesEl) : undefined;
    return layoutY === undefined || scale === undefined
      ? undefined
      : layoutY * scale;
  };

  // A drawer lists its cards rather than pinning them beside their text, so
  // opening one scrolls the document to the text it is about.
  const revealAnchor = (cardId: string) => {
    const scrollEl = scrollContainer;
    if (!scrollEl) {
      return;
    }
    const anchorY =
      lastKnownCardPositionsRef.current.get(cardId) ??
      layoutPlace(scrollEl, cardId);
    const origin = sidebarOrigin(scrollEl);
    if (anchorY === undefined || origin === null) {
      return;
    }
    const viewport = getEditorViewport(scrollEl);
    scrollEditorTo(scrollEl, {
      top: Math.max(
        0,
        anchorY +
          origin -
          (viewport.top - scrollEl.scrollTop) -
          viewport.height / 3,
      ),
      behavior: "instant",
    });
  };

  // Cards sit beside their anchors when positions are known; a drawer, and a
  // column before the first measurement, stack them instead.
  const hasPositions = !isDrawer && cardPositions.size > 0;

  // --- Shared styles ---
  const avatarStyle = (
    name: string,
    size: 28 | 22 = 28,
  ): React.CSSProperties => ({
    width: size,
    height: size,
    borderRadius: "50%",
    backgroundColor: getAvatarColor(name),
    color: "var(--doc-canvas-text)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    fontSize: size === 28 ? 12 : 10,
    fontWeight: 500,
    flexShrink: 0,
  });

  const submitButtonStyle = (enabled: boolean): React.CSSProperties => ({
    minHeight: 28,
    padding: "5px 12px",
    fontSize: 12,
    border: enabled
      ? "1px solid var(--primary, var(--doc-primary))"
      : "1px solid var(--border, var(--doc-border))",
    borderRadius: 6,
    background: enabled
      ? "var(--primary, var(--doc-primary))"
      : "var(--muted, var(--doc-bg))",
    color: enabled
      ? "var(--primary-foreground, var(--doc-page))"
      : "var(--muted-foreground, var(--doc-text-muted))",
    cursor: enabled ? "pointer" : "default",
    fontWeight: 500,
    fontFamily: "inherit",
  });

  const cardContainerStyle = (
    cardId: string,
    isExpanded: boolean,
    yPos: number | undefined,
  ): React.CSSProperties => {
    const isKnown = knownCards.has(cardId);
    // New cards (first render with position): fade in, no top transition
    // Known cards: transition top smoothly
    // Cards without position yet: hidden completely (no transition)
    const isNewCard = !isKnown && yPos !== undefined;
    const noPosition = hasPositions && yPos === undefined;
    const positionStyle = (() => {
      if (!hasPositions) {
        return { marginBottom: 6 };
      }
      if (yPos !== undefined) {
        return {
          position: "absolute" as const,
          top: yPos,
          left: 0,
          right: 0,
          opacity: 1,
        };
      }
      return {
        position: "absolute" as const,
        top: 0,
        left: 0,
        right: 0,
        opacity: 0,
        visibility: "hidden" as const,
      };
    })();
    let transition = "none";
    if (!noPosition && isNewCard) {
      transition = "opacity 0.2s ease, box-shadow 0.2s ease";
    } else if (!noPosition && initialPositionsDone) {
      transition = "opacity 0.2s ease, box-shadow 0.2s ease, top 0.15s ease";
    }
    return {
      ...positionStyle,
      padding: isExpanded ? "8px 10px" : "7px 9px",
      borderRadius: 6,
      backgroundColor: "var(--doc-page)",
      cursor: "pointer",
      boxShadow: isExpanded
        ? "0 1px 2px rgba(60,64,67,0.22), 0 3px 8px rgba(60,64,67,0.12)"
        : "0 1px 2px rgba(60,64,67,0.16), 0 2px 5px rgba(60,64,67,0.08)",
      transition,
    };
  };

  // Shared reply thread renderer (used by comment cards)
  const renderReplies = (replies: readonly Comment[], isExpanded: boolean) => {
    if (replies.length === 0) {
      return null;
    }
    return (
      <div style={{ marginTop: 8 }}>
        {(isExpanded ? replies : replies.slice(-1)).map((reply) => (
          <div
            key={reply.id}
            style={{
              marginBottom: isExpanded ? 6 : 0,
              paddingTop: 6,
              borderTop: "1px solid var(--doc-border)",
            }}
          >
            <div style={{ display: "flex", alignItems: "flex-start", gap: 8 }}>
              <div style={avatarStyle(reply.author || "U", 22)}>
                {getInitials(reply.author || "U")}
              </div>
              <div style={{ flex: 1, minWidth: 0 }}>
                <div
                  style={{
                    fontSize: 12,
                    fontWeight: 600,
                    color: "var(--doc-text)",
                  }}
                >
                  {reply.author || "Unknown"}
                </div>
                <div style={{ fontSize: 10, color: "var(--doc-text-muted)" }}>
                  {formatDate(reply.date, locale)}
                </div>
              </div>
            </div>
            <div
              style={{
                fontSize: 12,
                color: "var(--doc-text)",
                lineHeight: "17px",
                marginTop: 4,
                ...(!isExpanded
                  ? {
                      overflow: "hidden",
                      display: "-webkit-box",
                      WebkitLineClamp: 2,
                      WebkitBoxOrient: "vertical" as const,
                    }
                  : {}),
              }}
            >
              {renderCommentText(reply)}
            </div>
          </div>
        ))}
        {!isExpanded && replies.length > 1 && (
          <div
            style={{
              fontSize: 11,
              color: "var(--doc-text-muted)",
              marginTop: 4,
            }}
          >
            {t("comments.moreReplies", {
              count: String(replies.length - 1),
            })}
          </div>
        )}
      </div>
    );
  };

  // Reply input renderer (used by comment cards)
  const renderReplySection = (replyKey: number) => (
    <div
      onClick={(e) => e.stopPropagation()}
      role="presentation"
      onKeyDown={(e) => e.stopPropagation()}
      style={{ marginTop: 8 }}
    >
      {replyingTo === replyKey ? (
        <div>
          {CommentComposerInput ? (
            <CommentComposerSlot
              component={CommentComposerInput}
              kind="reply"
              value={replyText}
              onChange={setReplyText}
              inputRef={replyField.attach}
              onKeyDown={handleReplyKeyDown}
              placeholder={t("comments.replyPlaceholder")}
              aria-label={t("comments.replyPlaceholder")}
            />
          ) : (
            <input
              ref={(el) => el?.focus({ preventScroll: true })}
              type="text"
              value={replyText}
              onChange={(e) => setReplyText(e.target.value)}
              onMouseDown={(e) => e.stopPropagation()}
              onKeyDown={handleReplyKeyDown}
              placeholder={t("comments.replyPlaceholder")}
              style={{
                width: "100%",
                border: "1px solid var(--doc-primary)",
                borderRadius: 6,
                outline: "none",
                fontSize: 12,
                padding: "7px 10px",
                boxSizing: "border-box",
                color: "var(--doc-text)",
                backgroundColor: "var(--doc-page)",
              }}
            />
          )}
          <div
            style={{
              display: "flex",
              justifyContent: "flex-end",
              gap: 8,
              marginTop: 8,
            }}
          >
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                closeReply();
              }}
              style={CANCEL_BUTTON_STYLE}
            >
              {t("comments.cancel")}
            </button>
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                submitReply();
              }}
              disabled={!replyText.trim()}
              style={submitButtonStyle(!!replyText.trim())}
            >
              {t("comments.reply")}
            </button>
          </div>
        </div>
      ) : (
        <input
          readOnly
          onMouseDown={(e) => e.stopPropagation()}
          onClick={(e) => {
            e.stopPropagation();
            setReplyingTo(replyKey);
          }}
          placeholder={t("comments.replyPlaceholder")}
          style={{
            width: "100%",
            border: "1px solid var(--doc-border)",
            borderRadius: 6,
            outline: "none",
            fontSize: 12,
            padding: "7px 10px",
            color: "var(--doc-text-subtle)",
            cursor: "text",
            backgroundColor: "var(--doc-page)",
            boxSizing: "border-box",
          }}
        />
      )}
    </div>
  );

  const renderCommentCard = (comment: Comment) => {
    const replies = getReplies(comment.id);
    const cardId = `comment-${comment.id}`;
    const isExpanded = expandedCard === cardId;
    const isActive = activeCommentId === comment.id;
    const yPos = cardPositions.get(cardId);
    return (
      // oxlint-disable-next-line jsx-a11y/no-static-element-interactions -- card is a clickable container with nested buttons/input; role="button" would be invalid, keyboard handler provides Enter/Space access
      <div
        key={comment.id}
        ref={(el) => {
          if (el) {
            cardRefs.current.set(cardId, el);
          } else {
            cardRefs.current.delete(cardId);
          }
        }}
        data-comment-id={comment.id}
        className="docx-comment-card"
        onClick={(event) => {
          containedHandler(() => handleCardClick(cardId, comment.id))(event);
        }}
        onKeyDown={(e) => {
          if (e.key === "Enter" || e.key === " ") {
            handleCardClick(cardId, comment.id);
          }
        }}
        onMouseDown={containedHandler((e: React.MouseEvent) =>
          e.stopPropagation(),
        )}
        style={{
          ...cardContainerStyle(cardId, isExpanded, yPos),
          opacity: comment.done ? 0.6 : 1,
          outline: isActive
            ? "2px solid var(--doc-primary, var(--primary))"
            : "none",
          outlineOffset: 2,
        }}
      >
        {/* Header: avatar + name/date + actions */}
        <div style={{ display: "flex", alignItems: "flex-start", gap: 8 }}>
          <div style={avatarStyle(comment.author || "U")}>
            {getInitials(comment.author || "U")}
          </div>
          <div style={{ flex: 1, minWidth: 0 }}>
            <div
              style={{
                fontSize: 12,
                fontWeight: 600,
                color: "var(--doc-text)",
              }}
            >
              {comment.author || "Unknown"}
            </div>
            <div style={{ fontSize: 10, color: "var(--doc-text-muted)" }}>
              {formatDate(comment.date, locale)}
            </div>
          </div>
          {isExpanded && (
            <div
              style={{
                display: "flex",
                gap: 2,
                marginTop: 1,
                position: "relative",
              }}
            >
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onCommentResolve?.(comment.id);
                }}
                title="Resolve"
                style={ICON_BUTTON_STYLE}
              >
                <CheckIcon size={16} />
              </button>
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  setMenuOpenFor(menuOpenFor === cardId ? null : cardId);
                }}
                title="More options"
                style={ICON_BUTTON_STYLE}
              >
                <MoreVerticalIcon size={16} />
              </button>
              {menuOpenFor === cardId && (
                <div
                  onClick={(e) => e.stopPropagation()}
                  onKeyDown={(e) => e.stopPropagation()}
                  onMouseDown={(e) => e.stopPropagation()}
                  role="menu"
                  tabIndex={-1}
                  style={{
                    position: "absolute",
                    top: 28,
                    right: 0,
                    background: "var(--doc-page)",
                    borderRadius: 6,
                    boxShadow:
                      "0 2px 6px var(--doc-shadow-md, rgba(60,64,67,0.3)), 0 1px 2px var(--doc-shadow-sm, rgba(60,64,67,0.15))",
                    zIndex: 100,
                    minWidth: 120,
                    padding: "4px 0",
                  }}
                >
                  <button
                    type="button"
                    onClick={() => {
                      setMenuOpenFor(null);
                      onCommentDelete?.(comment.id);
                    }}
                    style={{
                      display: "block",
                      width: "100%",
                      padding: "7px 12px",
                      border: "none",
                      background: "none",
                      textAlign: "left",
                      fontSize: 12,
                      color: "var(--doc-text)",
                      cursor: "pointer",
                      fontFamily: "inherit",
                    }}
                    onMouseOver={(e) => {
                      e.currentTarget.style.backgroundColor =
                        "var(--doc-primary-light)";
                    }}
                    onFocus={(e) => {
                      e.currentTarget.style.backgroundColor =
                        "var(--doc-primary-light)";
                    }}
                    onMouseOut={(e) => {
                      e.currentTarget.style.backgroundColor = "transparent";
                    }}
                    onBlur={(e) => {
                      e.currentTarget.style.backgroundColor = "transparent";
                    }}
                  >
                    {t("delete")}
                  </button>
                </div>
              )}
            </div>
          )}
        </div>

        {/* Comment body */}
        <div
          style={{
            fontSize: 12,
            color: "var(--doc-text)",
            lineHeight: "17px",
            marginTop: 5,
          }}
        >
          {renderCommentText(comment)}
        </div>

        {renderReplies(replies, isExpanded)}

        {/* Reply input */}
        {isExpanded && !comment.done && renderReplySection(comment.id)}
      </div>
    );
  };

  return (
    // eslint-disable-next-line jsx-a11y/no-noninteractive-element-interactions -- stopPropagation prevents global handlers from hijacking clicks inside the sidebar
    <aside
      ref={sidebarRef}
      className="docx-comments-sidebar"
      aria-label={t("comments.visibility")}
      data-folio-comments-surface={surface}
      data-testid="folio-comments"
      tabIndex={isDrawer ? -1 : undefined}
      style={{
        position: "absolute",
        top: isDrawer ? drawerBox.top : topOffset,
        left:
          (isDrawer ? measuredLeft : columnStart) ??
          `calc(50% - 120px + ${pageWidth / 2 + PANEL_METRICS.commentsGap}px)`,
        bottom: 0,
        width: isDrawer ? drawerBox.width : SIDEBAR_WIDTH,
        fontFamily: "inherit",
        zIndex: isDrawer ? 46 : 40,
        overflowY: "visible",
        overflowX: "visible",
        opacity:
          isDrawer || initialPositionsDone || cardPositions.size > 0 ? 1 : 0,
        pointerEvents:
          isDrawer || initialPositionsDone || cardPositions.size > 0
            ? "auto"
            : "none",
        transition: "opacity 0.15s ease",
        ...(isDrawer ? DRAWER_SURFACE_STYLE : COLUMN_SURFACE_STYLE),
      }}
      onMouseDown={containedHandler((e: React.MouseEvent) =>
        e.stopPropagation(),
      )}
    >
      {/* Cards container — relative for absolute card positioning; in a
          drawer, a list pinned to the viewport that scrolls on its own. */}
      <div
        data-folio-scroll={isDrawer ? "" : undefined}
        style={
          isDrawer
            ? {
                position: "sticky",
                top: TOOLBAR_INSET,
                maxHeight: drawerBox.height || undefined,
                overflowY: "auto",
                paddingBlock: PANEL_METRICS.commentsGap,
                boxSizing: "border-box",
              }
            : { position: "relative" }
        }
      >
        {/* New comment input — positioned like other cards via cardPositions */}
        {isAddingComment && (
          <div
            ref={(el) => {
              if (el) {
                cardRefs.current.set("new-comment-input", el);
              } else {
                cardRefs.current.delete("new-comment-input");
              }
            }}
            style={{
              ...(() => {
                const yPos = cardPositions.get("new-comment-input");
                if (!hasPositions) {
                  return { marginBottom: 8 };
                }
                if (yPos !== undefined) {
                  return {
                    position: "absolute" as const,
                    top: yPos,
                    left: 0,
                    right: 0,
                  };
                }
                return {
                  position: "relative" as const,
                  marginBottom: 8,
                };
              })(),
              padding: 10,
              borderRadius: 6,
              border: "1px solid var(--border, var(--doc-border))",
              backgroundColor: "var(--popover, var(--doc-page))",
              color: "var(--popover-foreground, var(--doc-text))",
              boxShadow: "0 12px 36px var(--doc-shadow-md, rgba(0,0,0,0.28))",
              zIndex: 50,
            }}
          >
            {CommentComposerInput ? (
              <CommentComposerSlot
                component={CommentComposerInput}
                kind="comment"
                value={newCommentText}
                onChange={setNewCommentText}
                inputRef={commentField.attach}
                onKeyDown={handleNewCommentKeyDown}
                placeholder={t("comments.addPlaceholder")}
                aria-label={t("comments.addPlaceholder")}
              />
            ) : (
              <textarea
                ref={(el) => el?.focus({ preventScroll: true })}
                value={newCommentText}
                onChange={(e) => setNewCommentText(e.target.value)}
                onMouseDown={(e) => e.stopPropagation()}
                onKeyDown={handleNewCommentKeyDown}
                placeholder={t("comments.addPlaceholder")}
                style={{
                  width: "100%",
                  border: "1px solid var(--input, var(--doc-border-input))",
                  borderRadius: 6,
                  outline: "none",
                  resize: "none",
                  fontSize: 13,
                  lineHeight: "18px",
                  padding: "8px 9px",
                  fontFamily: "inherit",
                  minHeight: 64,
                  boxSizing: "border-box",
                  color: "var(--foreground, var(--doc-text))",
                  background: "var(--background, var(--doc-page))",
                }}
              />
            )}
            <div
              style={{
                display: "flex",
                justifyContent: "flex-end",
                gap: 8,
                marginTop: 8,
              }}
            >
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onCancelAddComment?.();
                  setNewCommentText("");
                }}
                style={CANCEL_BUTTON_STYLE}
              >
                {t("comments.cancel")}
              </button>
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  handleNewCommentSubmit();
                }}
                disabled={!newCommentText.trim()}
                style={submitButtonStyle(!!newCommentText.trim())}
              >
                {t("comment")}
              </button>
            </div>
          </div>
        )}

        {/* Comments */}
        {visibleComments.map((comment) => renderCommentCard(comment))}

        {/* Empty state */}
        {visibleComments.length === 0 && !isAddingComment && (
          <div
            style={{
              padding: "24px 16px",
              textAlign: "center",
              color: "var(--doc-text-subtle)",
              fontSize: 13,
            }}
          >
            {t("comments.noComments")}
          </div>
        )}
      </div>
    </aside>
  );
};

// Keep each field's ref stable so a rerender cannot steal focus from its picker.
const useComposerField = () => {
  const ref = useRef<HTMLInputElement | HTMLTextAreaElement | null>(null);
  const attach = useCallback(
    (element: HTMLInputElement | HTMLTextAreaElement | null) => {
      ref.current = element;
      element?.focus({ preventScroll: true });
    },
    [],
  );
  return { ref, attach };
};
