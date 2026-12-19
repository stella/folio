/**
 * Pages-area pointer composable — owns every mousedown / mousemove /
 * click / dblclick / scroll handler on the pages viewport, plus the
 * incidental state those handlers own: multi-click detection, drag
 * selection, the table quick-insert button, the header/footer
 * double-click editor state, and the page-indicator scroll tracker.
 * Reads `selectedImage` / `imageInteracting` from `useImageActions`
 * and the table-resize bridge from `useTableResize`. The
 * selection-overlay (caret + text-rect) primitive `clearOverlay`
 * still lives in the parent — passed in as a callback.
 */
import { type Command, NodeSelection, TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import {
  onBeforeUnmount,
  onMounted,
  type Ref,
  ref,
  type ShallowRef,
  shallowRef,
  watch,
} from "vue";

import {
  createCanonicalHeaderFooterOperation,
  type DocumentOp,
  removeCanonicalHeaderFooterOperations,
} from "@stll/folio-core/canonical/canonicalOperations";
import type { NoteStoryKey } from "@stll/folio-core/controller/noteEditorManager";
import { clickToPositionInHfSlot } from "@stll/folio-core/layout-bridge/dom/findHfPmSpans";
import { findNoteStoryForTarget } from "@stll/folio-core/layout-bridge/dom/noteStoryDom";
import {
  detectTableInsertHover,
  TABLE_INSERT_HIDE_DELAY_MS,
} from "@stll/folio-core/layout-bridge/tableInsertHover";
import type { Layout } from "@stll/folio-core/layout-engine";
import { findImageElement } from "@stll/folio-core/layout-painter/imageLayout";
import {
  computeScrollPageInfo,
  type ScrollPageInfo,
} from "@stll/folio-core/paged-layout/scrollPageInfo";
import {
  createCellDragTracker,
  findCellPosFromPmPos,
} from "@stll/folio-core/prosemirror/cellDragSelection";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import type { Document } from "@stll/folio-core/types/document";
import {
  pickActiveHeaderFooterRId,
  resolveHeaderFooterContent,
} from "@stll/folio-core/utils/headerFooter";
import { readPaintedStart } from "@stll/folio-core/utils/paintedPositions";

import {
  type ImageSelectionInfo,
  imageSelectionInfo,
} from "../components/imageSelectionTypes";
import type { HyperlinkPopupData } from "../components/ui/hyperlinkPopupTypes";
import {
  resolvePos as resolvePosImpl,
  scrollVisiblePositionIntoView as scrollVisiblePositionIntoViewImpl,
  selectParagraph as selectParagraphImpl,
  selectWord as selectWordImpl,
} from "../utils/domQueries";
import { itemBefore } from "../utils/listItems";
import { viewportPosition } from "../utils/viewportPosition";
import { useDragAutoScroll } from "./useDragAutoScroll";

type CommandFactory = (...args: readonly unknown[]) => Command;
type Commands = Record<string, CommandFactory>;

type TableResizeApi = {
  tryStartResize: (e: MouseEvent, view: EditorView) => boolean;
  isResizing: Ref<boolean>;
};

export type TableInsertButton = {
  type: "row" | "column";
  x: number;
  y: number;
  cellPmPos: number;
};

export type HfEditState = {
  isFirstPage: boolean;
  pageNumber: number;
  position: "header" | "footer";
  rId: string | null;
  targetRect: {
    top: number;
    left: number;
    width: number;
    height: number;
  } | null;
};

export type UsePagesPointerOptions = {
  editorView: Ref<EditorView | null>;
  pagesRef: Ref<HTMLElement | null>;
  pagesViewportRef: Ref<HTMLElement | null>;
  scrollRootRef: Ref<HTMLElement | null>;
  selectedImage: ShallowRef<ImageSelectionInfo | null>;
  imageInteracting: Ref<boolean>;
  hyperlinkPopupData: Ref<HyperlinkPopupData | null>;
  readOnly: Ref<boolean>;
  showHeaderFooterEditing: Ref<boolean>;
  applyCanonicalOperations?: (operations: readonly DocumentOp[]) => boolean;
  zoom: Ref<number>;
  layout: Ref<Layout | null>;
  layoutSequence: Ref<number>;
  onPagesChange: (pages: { current: number; total: number }) => void;
  tableResize: TableResizeApi;
  getCommands: () => Commands;
  getDocument: () => Document | null;
  reLayout: () => void;
  clearOverlay: () => void;
  /** Synchronize persistent header/footer views after document-model changes. */
  syncHfPMs: () => void;
  /** Resolve the persistent EditorView for an HF instance (for click routing). */
  getHfPmView: (rId: string) => EditorView | null;
  /** Open a footnote or endnote story from a painted reference/body. */
  openNoteStory: (story: NoteStoryKey) => void;
  closeNoteStory: () => void;
  getActiveNoteView: () => EditorView | null;
};

const MULTI_CLICK_DELAY = 500;

export type UsePagesPointerReturn = {
  tableInsertButton: Ref<TableInsertButton | null>;
  hfEdit: ShallowRef<HfEditState | null>;
  scrollPageInfo: Ref<ScrollPageInfo>;
  handleViewportScroll: () => void;
  resolvePos: (clientX: number, clientY: number) => number | null;
  setPmSelection: (anchor: number, head?: number) => void;
  scrollVisiblePositionIntoView: (pmPos: number) => void;
  navigateToBookmark: (bookmarkName: string) => void;
  handlePagesMouseDown: (event: MouseEvent) => void;
  handlePagesMouseMove: (event: MouseEvent) => void;
  handlePagesClick: (event: MouseEvent) => void;
  handlePagesDoubleClick: (event: MouseEvent) => void;
  handleTableInsertClick: (event: MouseEvent) => void;
  clearTableInsertTimer: () => void;
  handleHfSave: () => void;
  handleHfRemove: () => void;
};

export function usePagesPointer(
  opts: UsePagesPointerOptions,
): UsePagesPointerReturn {
  // ─── Table quick-action "+" button ──────────────────────────────────────
  const tableInsertButton = ref<TableInsertButton | null>(null);
  let tableInsertHideTimer: ReturnType<typeof setTimeout> | null = null;
  function clearTableInsertTimer() {
    if (tableInsertHideTimer !== null) {
      clearTimeout(tableInsertHideTimer);
      tableInsertHideTimer = null;
    }
  }

  // ─── Inline header/footer editor ────────────────────────────────────────
  // The edit descriptor is replaced atomically when the active painted page changes.
  const hfEdit = shallowRef<HfEditState | null>(null);

  // ─── Multi-click detection (double = word, triple = paragraph) ──────────
  let lastClickTime = 0;
  let lastClickPos: number | null = null;
  let clickCount = 0;

  // ─── Drag-to-select ─────────────────────────────────────────────────────
  let isDragging = false;
  let dragAnchor: number | null = null;
  const cellDrag = createCellDragTracker();

  const dragAutoScroll = useDragAutoScroll({
    pagesContainer: opts.pagesRef,
    onScrollExtendSelection: (clientX, clientY) => {
      if (!isDragging || dragAnchor === null) return;
      const pos = resolvePos(clientX, clientY);
      if (pos !== null && pos !== dragAnchor) setPmSelection(dragAnchor, pos);
    },
  });

  // ─── Page-indicator overlay ─────────────────────────────────────────────
  const scrollPageInfo = ref<ScrollPageInfo>({
    currentPage: 1,
    totalPages: 1,
    visible: false,
  });
  let scrollFadeTimer: ReturnType<typeof setTimeout> | null = null;

  function resolvePos(clientX: number, clientY: number): number | null {
    return resolvePosImpl(
      opts.pagesRef.value,
      opts.editorView.value,
      clientX,
      clientY,
    );
  }

  /**
   * The PM EditorView every pointer gesture flows through. When HF edit
   * mode is active and the matching persistent HF view exists, that's the
   * "active" view; otherwise (or as a fallback) it's the body PM.
   */
  function activeView(): EditorView | null {
    const hf = hfEdit.value;
    if (hf?.rId) {
      const v = opts.getHfPmView(hf.rId);
      if (v) return v;
    }
    return opts.editorView.value;
  }

  function resolvePointerPos(clientX: number, clientY: number): number | null {
    const edit = hfEdit.value;
    const pages = opts.pagesRef.value;
    const view = activeView();
    if (edit?.rId && pages && view !== opts.editorView.value) {
      const position = clickToPositionInHfSlot(
        pages,
        edit.position,
        edit.rId,
        clientX,
        clientY,
      );
      if (position === null || position < 0) {
        return null;
      }
      return Math.min(position, view?.state.doc.content.size ?? position);
    }
    return resolvePos(clientX, clientY);
  }

  function setPmSelection(anchor: number, head?: number) {
    const view = activeView();
    if (!view) return;
    try {
      const $anchor = view.state.doc.resolve(anchor);
      const $head = head !== undefined ? view.state.doc.resolve(head) : $anchor;
      const sel = TextSelection.between($anchor, $head);
      view.dispatch(view.state.tr.setSelection(sel));
    } catch {
      // Position invalid for this doc (e.g. body pos passed to HF view).
    }
  }

  function scrollVisiblePositionIntoView(pmPos: number) {
    scrollVisiblePositionIntoViewImpl(opts.pagesRef.value, pmPos);
  }

  function selectWord(pos: number) {
    selectWordImpl(
      opts.pagesRef.value,
      pos,
      setPmSelection,
      hfEdit.value?.position,
    );
  }

  function selectParagraph(pos: number) {
    selectParagraphImpl(
      opts.pagesRef.value,
      pos,
      setPmSelection,
      hfEdit.value?.position,
    );
  }

  function navigateToBookmark(bookmarkName: string) {
    const view = opts.editorView.value;
    if (!view) return;
    let targetPos: number | null = null;
    view.state.doc.descendants((node, pos) => {
      if (targetPos !== null) return false;
      const raw: unknown = node.attrs["bookmarks"];
      if (Array.isArray(raw)) {
        const bookmarks: readonly unknown[] = raw;
        for (const b of bookmarks) {
          if (
            b !== null &&
            typeof b === "object" &&
            "name" in b &&
            b.name === bookmarkName
          ) {
            targetPos = pos;
            return false;
          }
        }
      }
      return true;
    });
    if (targetPos === null) return;
    scrollVisiblePositionIntoView(targetPos);
    try {
      setPmSelection(Math.min(targetPos + 1, view.state.doc.content.size));
    } catch {
      // Bookmark target may be a non-text selectable position; fall back to the
      // start position so the click still moves the editor near the target.
      setPmSelection(targetPos);
    }
  }

  /**
   * Show / hide the "+" insert button as the cursor moves near a
   * table's edges. Hide is debounced through `TABLE_INSERT_HIDE_DELAY_MS`
   * so transient gaps between cells don't make the button flicker.
   */
  function handlePagesMouseMove(event: MouseEvent) {
    if (opts.readOnly.value) return;
    // Skip the hit-test during text drag-selects so the (+) doesn't
    // pop in mid-selection when the drag path crosses a table edge.
    if (isDragging) return;
    const pagesEl = opts.pagesRef.value;
    if (!pagesEl) return;
    const viewportEl = opts.pagesViewportRef.value;
    if (!viewportEl) return;
    if (!(event.target instanceof HTMLElement)) return;
    if (event.target.closest(".docx-editor-vue__note-editor")) return;

    const hit = detectTableInsertHover({
      mouseX: event.clientX,
      mouseY: event.clientY,
      pagesContainer: pagesEl,
      target: event.target,
      hfEditMode: hfEdit.value?.position ?? null,
    });

    if (!hit) {
      if (tableInsertHideTimer === null) {
        tableInsertHideTimer = setTimeout(() => {
          tableInsertButton.value = null;
          tableInsertHideTimer = null;
        }, TABLE_INSERT_HIDE_DELAY_MS);
      }
      return;
    }

    const position = viewportPosition({
      clientX: hit.clientX,
      clientY: hit.clientY,
      viewport: viewportEl.getBoundingClientRect(),
    });
    tableInsertButton.value = {
      type: hit.type,
      x: position.left,
      y: position.top,
      cellPmPos: hit.cellPmPos,
    };
    clearTableInsertTimer();
  }

  /**
   * Insert a row below / column to the right of the target cell. The
   * core `addRowBelow` / `addColumnRight` commands read the current
   * PM selection to know which cell to extend, so we plant a caret
   * inside the hovered cell first.
   */
  function handleTableInsertClick(event: MouseEvent) {
    event.preventDefault();
    event.stopPropagation();
    const btn = tableInsertButton.value;
    const view = opts.editorView.value;
    if (!btn || !view) return;
    const tr = view.state.tr.setSelection(
      TextSelection.create(view.state.doc, btn.cellPmPos + 1),
    );
    view.dispatch(tr);
    const cmds = opts.getCommands();
    const factory =
      btn.type === "row" ? cmds["addRowBelow"] : cmds["addColumnRight"];
    if (!factory) return;
    executeEditorCommand(view, factory());
    tableInsertButton.value = null;
    view.focus();
  }

  /**
   * Single-click on a hyperlink → surface the popup or navigate internal
   * bookmarks. Browser default navigation stays suppressed so drag-selects
   * ending on links do not unexpectedly leave the document.
   */
  function handlePagesClick(event: MouseEvent) {
    const el = event.target;
    if (
      el instanceof HTMLElement &&
      el.closest(".docx-editor-vue__note-editor")
    )
      return;
    const anchor =
      el instanceof HTMLElement
        ? el.closest<HTMLAnchorElement>("a[href]")
        : null;
    if (!anchor) return;
    event.preventDefault();
    const href = anchor.getAttribute("href") ?? "";
    if (href.startsWith("#")) {
      const bookmarkName = href.slice(1);
      if (bookmarkName) navigateToBookmark(bookmarkName);
      return;
    }
    // Route through the active view (the header/footer PM when editing one),
    // not the body PM. Empty hrefs still surface the popup (so the user can
    // add/edit a URL), matching React.
    const view = activeView();
    const hasRangeSelection =
      view && view.state.selection.from !== view.state.selection.to;
    if (hasRangeSelection) return;
    // Compute popup position relative to the pages viewport so the popup
    // can render inside the scroll context — the browser then repositions
    // it on scroll via CSS alone, no JS listener needed.
    const viewport = opts.pagesViewportRef.value;
    if (!viewport) return;
    const linkRect = anchor.getBoundingClientRect();
    const position = viewportPosition({
      clientX: linkRect.left,
      clientY: linkRect.bottom,
      viewport: viewport.getBoundingClientRect(),
    });
    const title = anchor.getAttribute("title");
    opts.hyperlinkPopupData.value = {
      href,
      displayText: anchor.textContent ?? "",
      position: {
        top: position.top + 4,
        left: position.left,
      },
      ...(title ? { tooltip: title } : {}),
    };
  }

  function handlePagesDoubleClick(event: MouseEvent) {
    if (opts.readOnly.value) return;
    if (!(event.target instanceof HTMLElement)) return;
    const target = event.target;
    if (target.closest(".docx-editor-vue__note-editor")) return;
    const noteStory = findNoteStoryForTarget(target);
    if (noteStory) {
      event.preventDefault();
      event.stopPropagation();
      if (hfEdit.value) handleHfSave();
      opts.openNoteStory(noteStory);
      return;
    }
    if (hfEdit.value) return;
    const headerEl = target.closest<HTMLElement>(".layout-page-header");
    const footerEl = target.closest<HTMLElement>(".layout-page-footer");
    const hfEl = headerEl ?? footerEl;
    if (!hfEl) return;
    if (!opts.showHeaderFooterEditing.value) return;

    const position: "header" | "footer" = headerEl ? "header" : "footer";

    // No scroll-to-page-1 — HF content is shared across pages by `r:id`,
    // so edits propagate to every painted instance automatically.
    const doc = opts.getDocument();
    if (!doc?.package) return;

    const pageElement = hfEl.closest<HTMLElement>("[data-page-number]");
    const pageNumber = Number.parseInt(
      pageElement?.dataset["pageNumber"] ?? "1",
      10,
    );
    let resolution = resolveHeaderFooterContent(doc.package);
    const isFirstPage = resolution.hasTitlePg && pageNumber === 1;
    let rId = pickActiveHeaderFooterRId(resolution, position, isFirstPage);

    if (!rId) {
      const layoutPages = opts.layout.value?.pages;
      const sectionIndex =
        layoutPages === undefined
          ? undefined
          : itemBefore(layoutPages, pageNumber)?.sectionIndex;
      const operation = createCanonicalHeaderFooterOperation({
        document: doc,
        position,
        referenceType: isFirstPage ? "first" : "default",
        ...(sectionIndex === undefined ? {} : { sectionIndex }),
      });
      if (!opts.applyCanonicalOperations?.([operation])) return;
      const materialized = opts.getDocument();
      rId = operation.story.rId;
      if (!materialized) return;
      opts.syncHfPMs();
      opts.reLayout();
      resolution = resolveHeaderFooterContent(materialized.package);
      rId ??= pickActiveHeaderFooterRId(resolution, position, isFirstPage);
    }
    if (!rId) return;
    const activeRId = rId;

    // The inline editor is a sibling of the scaled pages, inside the
    // unscaled viewport; keep the painted rectangle's client-pixel dimensions.
    const viewport = opts.pagesViewportRef.value;
    if (!viewport) return;
    const elRect = hfEl.getBoundingClientRect();
    const vpRect = viewport.getBoundingClientRect();
    hfEdit.value = {
      isFirstPage,
      pageNumber,
      position,
      rId: activeRId,
      targetRect: {
        ...viewportPosition({
          clientX: elRect.left,
          clientY: elRect.top,
          viewport: vpRect,
        }),
        width: elRect.width,
        height: elRect.height,
      },
    };
    requestAnimationFrame(() => {
      const view = opts.getHfPmView(activeRId);
      if (!view) return;
      const pos = clickToPositionInHfSlot(
        opts.pagesRef.value ?? hfEl,
        position,
        activeRId,
        event.clientX,
        event.clientY,
      );
      if (pos !== null) {
        const clamped = Math.max(0, Math.min(pos, view.state.doc.content.size));
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, clamped),
          ),
        );
      }
      view.focus();
    });
  }

  // The session holds every story's edits; closing the editor saves nothing.
  function handleHfSave() {
    hfEdit.value = null;
    opts.syncHfPMs();
  }

  watch(
    opts.readOnly,
    (isReadOnly) => {
      if (isReadOnly && hfEdit.value) handleHfSave();
    },
    { flush: "sync" },
  );

  function handleHfRemove() {
    const doc = opts.getDocument();
    const edit = hfEdit.value;
    if (!doc?.package || !edit || !edit.rId) {
      hfEdit.value = null;
      return;
    }
    const operations = removeCanonicalHeaderFooterOperations({
      document: doc,
      position: edit.position,
      rId: edit.rId,
    });
    if (!opts.applyCanonicalOperations?.(operations)) return;
    hfEdit.value = null;
    opts.syncHfPMs();
    opts.reLayout();
  }

  function handlePagesMouseDown(event: MouseEvent) {
    if (event.button !== 0) {
      // Non-left buttons (e.g. middle-click) can trigger a native auxclick
      // navigation on an <a> before any click-time sanitization runs. Block
      // navigation for those; everything else in this handler is left-click
      // only.
      const auxTarget =
        event.target instanceof HTMLElement ? event.target : null;
      if (auxTarget?.closest<HTMLAnchorElement>("a[href]")) {
        event.preventDefault();
      }
      return;
    }
    if (opts.imageInteracting.value) return;
    const body = opts.editorView.value;
    if (!body) return;

    const target = event.target;
    const targetEl = target instanceof HTMLElement ? target : null;

    if (targetEl?.closest(".docx-editor-vue__note-editor")) return;

    if (opts.getActiveNoteView()) {
      opts.closeNoteStory();
    }

    // HF mode: clicks OUTSIDE the painted HF area close edit mode and refocus
    // the body PM. The body-PM-selection branch below also falls through, so
    // the next keystroke lands at the click site in the body.
    if (hfEdit.value && targetEl) {
      const isInHfArea =
        targetEl.closest(".layout-page-header") ||
        targetEl.closest(".layout-page-footer") ||
        targetEl.closest(".hf-inline-editor");
      if (!isInHfArea) {
        handleHfSave();
        body.focus();
        // Fall through — body-selection path resolves cursor at click coord.
      } else {
        const edit = hfEdit.value;
        const slot = targetEl.closest<HTMLElement>(
          `.layout-page-${edit.position}`,
        );
        const page = slot?.closest<HTMLElement>("[data-page-number]");
        const viewport = opts.pagesViewportRef.value;
        if (slot && page && viewport) {
          const pageNumber = Number.parseInt(
            page.dataset["pageNumber"] ?? "1",
            10,
          );
          const slotRect = slot.getBoundingClientRect();
          const viewportRect = viewport.getBoundingClientRect();
          hfEdit.value = {
            ...edit,
            pageNumber,
            targetRect: {
              ...viewportPosition({
                clientX: slotRect.left,
                clientY: slotRect.top,
                viewport: viewportRect,
              }),
              width: slotRect.width,
              height: slotRect.height,
            },
          };
        }
      }
    }

    // Resolve the PM the user is currently editing (HF when active, body
    // otherwise). Every gesture below dispatches on this view.
    const view = activeView() ?? body;

    // Table resize: column / row / right-edge handles claim the gesture
    // regardless of which doc the cells belong to.
    if (!opts.readOnly.value && opts.tableResize.tryStartResize(event, view)) {
      return;
    }

    // Image click → NodeSelection on the active doc.
    const imageEl = findImageElement(target);
    if (imageEl) {
      event.preventDefault();
      event.stopPropagation();
      const pmStart = readPaintedStart(imageEl) ?? Number.NaN;
      if (!Number.isNaN(pmStart)) {
        try {
          view.dispatch(
            view.state.tr.setSelection(
              NodeSelection.create(view.state.doc, pmStart),
            ),
          );
        } catch {
          // Position may not be a valid node anchor.
        }
        opts.selectedImage.value = imageSelectionInfo(view, {
          element: imageEl,
          pmPos: pmStart,
        });
        opts.clearOverlay();
      }
      view.focus();
      return;
    }

    // Click outside an image clears the image selection.
    opts.selectedImage.value = null;

    event.preventDefault();

    const pos = resolvePointerPos(event.clientX, event.clientY);
    if (pos === null) {
      view.focus();
      return;
    }

    // Multi-click detection
    const now = Date.now();
    if (now - lastClickTime < MULTI_CLICK_DELAY && lastClickPos === pos) {
      clickCount++;
    } else {
      clickCount = 1;
    }
    lastClickTime = now;
    lastClickPos = pos;

    if (clickCount === 2) {
      selectWord(pos);
    } else if (clickCount >= 3) {
      selectParagraph(pos);
      clickCount = 0;
    } else if (event.shiftKey) {
      // Single click — shift-click extends, plain click collapses.
      const { from } = view.state.selection;
      setPmSelection(from, pos);
    } else {
      setPmSelection(pos);
      dragAnchor = pos;
      isDragging = true;
      // Record the cell under the press so a drag across cells promotes to a
      // CellSelection (null when the press isn't inside a table).
      cellDrag.begin(findCellPosFromPmPos(view, pos));
    }

    view.focus();
  }

  function handleMouseMove(event: MouseEvent) {
    if (!isDragging || dragAnchor === null) return;
    const pos = resolvePointerPos(event.clientX, event.clientY);
    if (pos !== null) {
      const view = activeView();
      // A drag that crosses cell boundaries becomes a CellSelection; when it
      // does, skip the text-selection update for this move.
      if (view && cellDrag.update(view, pos, event.clientX)) {
        dragAutoScroll.updateMousePosition(event.clientX, event.clientY);
        return;
      }
      if (pos !== dragAnchor) {
        setPmSelection(dragAnchor, pos);
      }
    }
    // Drive edge auto-scroll while dragging.
    dragAutoScroll.updateMousePosition(event.clientX, event.clientY);
  }

  function handleMouseUp() {
    isDragging = false;
    cellDrag.end();
    dragAutoScroll.stopAutoScroll();
  }

  let reportedSequence: number | undefined;
  function refreshPageInfo(source: "layout" | "scroll") {
    const container = opts.scrollRootRef.value;
    const layout = opts.layout.value;
    if (!container || !layout) return;
    const info = computeScrollPageInfo({
      pageHeights: layout.pages,
      scrollTop: container.scrollTop,
      clientHeight: container.clientHeight,
      zoom: opts.zoom.value,
      viewportPaddingTop: 24,
      pageGap: 24,
    });
    if (!info) return;
    const previous = scrollPageInfo.value;
    const visible = source === "scroll" || previous.visible;
    const changed =
      previous.currentPage !== info.currentPage ||
      previous.totalPages !== info.totalPages;
    if (changed || previous.visible !== visible)
      scrollPageInfo.value = { ...info, visible };
    if (changed || reportedSequence !== opts.layoutSequence.value) {
      reportedSequence = opts.layoutSequence.value;
      opts.onPagesChange({ current: info.currentPage, total: info.totalPages });
    }
  }

  watch(
    [opts.layout, opts.layoutSequence, opts.zoom, opts.scrollRootRef],
    () => refreshPageInfo("layout"),
    { flush: "post", immediate: true },
  );

  function handleViewportScroll() {
    refreshPageInfo("scroll");
    if (scrollFadeTimer) clearTimeout(scrollFadeTimer);
    scrollFadeTimer = setTimeout(() => {
      scrollPageInfo.value = { ...scrollPageInfo.value, visible: false };
    }, 600);
  }

  onMounted(() => {
    window.addEventListener("mousemove", handleMouseMove);
    window.addEventListener("mouseup", handleMouseUp);
  });

  onBeforeUnmount(() => {
    clearTableInsertTimer();
    window.removeEventListener("mousemove", handleMouseMove);
    window.removeEventListener("mouseup", handleMouseUp);
    if (scrollFadeTimer) clearTimeout(scrollFadeTimer);
  });

  return {
    tableInsertButton,
    hfEdit,
    scrollPageInfo,
    handleViewportScroll,
    resolvePos,
    setPmSelection,
    scrollVisiblePositionIntoView,
    navigateToBookmark,
    handlePagesMouseDown,
    handlePagesMouseMove,
    handlePagesClick,
    handlePagesDoubleClick,
    handleTableInsertClick,
    clearTableInsertTimer,
    handleHfSave,
    handleHfRemove,
  };
}
