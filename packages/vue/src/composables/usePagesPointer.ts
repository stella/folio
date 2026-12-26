/**
 * Pages-area pointer composable — owns every mousedown / mousemove /
 * click / dblclick handler on the pages viewport, plus the
 * incidental state those handlers own: multi-click detection, the running
 * pointer gesture (drag selection or table resize), the table quick-insert
 * button, the header/footer double-click editor state.
 * Reads `selectedImage` / `imageInteracting` from `useImageActions`. The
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
import { hostHandlesExternalLink } from "@stll/folio-core/controller/hostActions";
import type { NoteStoryKey } from "@stll/folio-core/controller/noteEditorManager";
import {
  BODY_SURFACE,
  createPointerGesture,
  type GestureSurface,
} from "@stll/folio-core/controller/pointerGesture";
import {
  clickToPositionInHfSlot,
  findHeaderFooterOnPage,
} from "@stll/folio-core/layout-bridge/dom/findHfPmSpans";
import { findNoteStoryForTarget } from "@stll/folio-core/layout-bridge/dom/noteStoryDom";
import {
  detectTableInsertHover,
  TABLE_INSERT_HIDE_DELAY_MS,
} from "@stll/folio-core/layout-bridge/tableInsertHover";
import type { Layout } from "@stll/folio-core/layout-engine";
import { findImageElement } from "@stll/folio-core/layout-painter/imageLayout";
import { bookmarkCaret } from "@stll/folio-core/prosemirror/bookmarkCaret";
import { applyCellSelection } from "@stll/folio-core/prosemirror/cellDragSelection";
import { linkTextAtCursor } from "@stll/folio-core/prosemirror/commands/hyperlink";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import type { Document } from "@stll/folio-core/types/document";
import {
  pickActiveHeaderFooterRId,
  resolveHeaderFooterContent,
} from "@stll/folio-core/utils/headerFooter";
import { readPaintedStart } from "@stll/folio-core/utils/paintedPositions";

import type { DocxEditorProps } from "../components/DocxEditor/types";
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
  onExternalLink?: DocxEditorProps["onExternalLink"];
  editorView: Ref<EditorView | null>;
  pagesRef: Ref<HTMLElement | null>;
  pagesViewportRef: Ref<HTMLElement | null>;
  selectedImage: ShallowRef<ImageSelectionInfo | null>;
  imageInteracting: Ref<boolean>;
  hyperlinkPopupData: Ref<HyperlinkPopupData | null>;
  readOnly: Ref<boolean>;
  showHeaderFooterEditing: Ref<boolean>;
  applyCanonicalOperations?: (operations: readonly DocumentOp[]) => boolean;
  /** The layout the pages show; `null` while they show a replaced document. */
  layout: Ref<Layout | null>;
  /** Lay an opened document out now instead of waiting for its fonts. */
  finishOpening: () => void;
  /** The zoom the pages are set to: 1 is 100%. */
  zoom: Readonly<Ref<number>>;
  /** Run a command in the body, through the session that owns the document. */
  runBodyCommand: (command: Command) => void;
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
  resolvePos: (clientX: number, clientY: number) => number | null;
  setPmSelection: (anchor: number, head?: number) => void;
  scrollVisiblePositionIntoView: (pmPos: number) => void;
  navigateToBookmark: (bookmarkName: string) => void;
  handlePagesMouseDown: (event: MouseEvent) => void;
  handlePagesMouseMove: (event: MouseEvent) => void;
  handlePagesClick: (event: MouseEvent) => void;
  handlePagesDoubleClick: (event: MouseEvent) => void;
  openHeaderFooter: (
    position: "header" | "footer",
    pageNumber: number,
  ) => boolean;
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
  // Controls placed on a replaced document's pages hold positions in them.
  watch(opts.layout, (layout) => {
    if (layout !== null) return;
    tableInsertButton.value = null;
    opts.selectedImage.value = null;
  });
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

  // ─── Drag-to-select and table resize ────────────────────────────────────
  const pointerGesture = createPointerGesture();

  const dragAutoScroll = useDragAutoScroll({
    pagesContainer: opts.pagesRef,
    onScrollExtendSelection: (clientX, clientY) => {
      const anchor = pointerGesture.textAnchor;
      if (pointerGesture.dragSurface() === null || anchor === null) return;
      const pos = resolvePos(clientX, clientY);
      if (pos !== null && pos !== anchor) setPmSelection(anchor, pos);
    },
  });

  /** The page container, laid out for the open document, or `null`. */
  function readCurrentPages(): HTMLElement | null {
    opts.finishOpening();
    return opts.layout.value === null ? null : opts.pagesRef.value;
  }

  function resolvePos(clientX: number, clientY: number): number | null {
    return resolvePosImpl(
      readCurrentPages(),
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
    return viewOf(activeSurface());
  }

  function activeSurface(): GestureSurface {
    const hf = hfEdit.value;
    return hf?.rId && opts.getHfPmView(hf.rId)
      ? { type: "headerFooter", kind: hf.position, rId: hf.rId }
      : BODY_SURFACE;
  }

  function viewOf(surface: GestureSurface): EditorView | null {
    return surface.type === "body"
      ? opts.editorView.value
      : opts.getHfPmView(surface.rId);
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
    scrollVisiblePositionIntoViewImpl(readCurrentPages(), pmPos);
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
    const caret = bookmarkCaret(view.state.doc, bookmarkName);
    if (caret === null) return;
    handleMouseUp();
    pointerGesture.clearTextAnchor();
    setPmSelection(caret);
    scrollVisiblePositionIntoView(caret);
  }

  /**
   * Show / hide the "+" insert button as the cursor moves near a
   * table's edges. Hide is debounced through `TABLE_INSERT_HIDE_DELAY_MS`
   * so transient gaps between cells don't make the button flicker.
   */
  function handlePagesMouseMove(event: MouseEvent) {
    if (opts.readOnly.value) return;
    // Skip the hit-test during a gesture so the (+) doesn't pop in when the
    // drag path crosses a table edge.
    if (pointerGesture.current.type !== "idle") return;
    // The button keeps a position, which a replaced document's pages cannot
    // give. A pointer move does not end the opening for it.
    if (opts.layout.value === null) return;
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
    view.dispatch(
      view.state.tr.setSelection(
        TextSelection.create(view.state.doc, btn.cellPmPos + 1),
      ),
    );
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
    const title = anchor.getAttribute("title");
    const link = {
      href,
      // The whole link's text, never the clicked fragment's.
      displayText: view ? (linkTextAtCursor(view.state, href) ?? "") : "",
      ...(title ? { tooltip: title } : {}),
    };
    if (
      hostHandlesExternalLink(
        { ...link, anchorEl: anchor },
        opts.onExternalLink,
      )
    ) {
      opts.hyperlinkPopupData.value = null;
      return;
    }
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
    opts.hyperlinkPopupData.value = {
      ...link,
      position: {
        top: position.top + 4,
        left: position.left,
      },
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
    activateHeaderFooter({
      position,
      pageNumber,
      rId,
      isFirstPage,
      hfEl,
      event,
    });
  }

  function openHeaderFooter(
    position: "header" | "footer",
    pageNumber: number,
  ): boolean {
    if (opts.readOnly.value || !opts.showHeaderFooterEditing.value)
      return false;
    const slot = findHeaderFooterOnPage(
      opts.pagesRef.value,
      position,
      pageNumber,
    );
    if (!slot || !opts.getHfPmView(slot.rId)) return false;
    const doc = opts.getDocument();
    if (!doc?.package) return false;
    const resolution = resolveHeaderFooterContent(doc.package);
    const isFirstPage = resolution.hasTitlePg && pageNumber === 1;
    if (
      slot.rId !== pickActiveHeaderFooterRId(resolution, position, isFirstPage)
    )
      return false;
    return activateHeaderFooter({
      position,
      pageNumber,
      rId: slot.rId,
      isFirstPage,
      hfEl: slot.element,
    });
  }

  function activateHeaderFooter({
    position,
    pageNumber,
    rId: activeRId,
    isFirstPage,
    hfEl,
    event,
  }: {
    position: "header" | "footer";
    pageNumber: number;
    rId: string;
    isFirstPage: boolean;
    hfEl: HTMLElement;
    event?: MouseEvent;
  }): boolean {
    // The inline editor is a sibling of the scaled pages, inside the
    // unscaled viewport; keep the painted rectangle's client-pixel dimensions.
    const viewport = opts.pagesViewportRef.value;
    if (!viewport) return false;
    opts.closeNoteStory();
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
      if (
        hfEdit.value?.rId !== activeRId ||
        hfEdit.value.pageNumber !== pageNumber
      )
        return;
      const view = opts.getHfPmView(activeRId);
      if (!view) return;
      const pos = !event
        ? null
        : clickToPositionInHfSlot(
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
    return true;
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
    const surface = activeSurface();
    const view = viewOf(surface) ?? body;

    // Table resize: column / row / right-edge handles claim the gesture
    // regardless of which doc the cells belong to.
    if (
      !opts.readOnly.value &&
      targetEl &&
      pointerGesture.beginResize({
        handle: targetEl,
        point: event,
        zoom: opts.zoom.value,
        buttons: event.buttons,
        surface,
        doc: view.state.doc,
      })
    ) {
      event.preventDefault();
      event.stopPropagation();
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
      pointerGesture.beginDrag({
        surface,
        anchor: pos,
        press: { doc: view.state.doc, pmPos: pos },
        cells: "pastText",
        buttons: event.buttons,
      });
    }

    view.focus();
  }

  function handleMouseMove(event: MouseEvent) {
    if (pointerGesture.missedRelease(event)) {
      handleMouseUp();
      return;
    }
    if (pointerGesture.resizeTo(event)) {
      event.preventDefault();
      return;
    }
    if (pointerGesture.dragSurface() === null) return;
    extendDrag(event);
    // Drive edge auto-scroll while dragging.
    dragAutoScroll.updateMousePosition(event.clientX, event.clientY);
  }

  function extendDrag({ clientX, clientY }: MouseEvent) {
    const pmPos = resolvePointerPos(clientX, clientY);
    const view = activeView();
    if (pmPos === null || !view) return;
    const selection = pointerGesture.dragTo({
      doc: view.state.doc,
      pmPos,
      clientX,
    });
    if (selection?.type === "cells") {
      applyCellSelection(view, selection.anchorCellPos, selection.headCellPos);
    } else if (selection && selection.head !== selection.anchor) {
      setPmSelection(selection.anchor, selection.head);
    }
  }

  function handleMouseUp() {
    const resize = pointerGesture.end((surface) => viewOf(surface)?.state.doc);
    dragAutoScroll.stopAutoScroll();
    if (resize === null) return;
    if (resize.surface.type === "body") {
      opts.runBodyCommand(resize.command);
      return;
    }
    const view = viewOf(resize.surface);
    if (view) executeEditorCommand(view, resize.command);
  }

  onMounted(() => {
    window.addEventListener("mousemove", handleMouseMove);
    window.addEventListener("mouseup", handleMouseUp);
  });

  onBeforeUnmount(() => {
    clearTableInsertTimer();
    window.removeEventListener("mousemove", handleMouseMove);
    window.removeEventListener("mouseup", handleMouseUp);
  });

  return {
    tableInsertButton,
    hfEdit,
    resolvePos,
    setPmSelection,
    scrollVisiblePositionIntoView,
    navigateToBookmark,
    handlePagesMouseDown,
    handlePagesMouseMove,
    handlePagesClick,
    handlePagesDoubleClick,
    openHeaderFooter,
    handleTableInsertClick,
    clearTableInsertTimer,
    handleHfSave,
    handleHfRemove,
  };
}
