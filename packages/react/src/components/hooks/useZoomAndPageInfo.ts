import {
  useCallback,
  useEffect,
  useEffectEvent,
  useLayoutEffect,
  useRef,
  useState,
} from "react";
import type { RefObject } from "react";

import type { FolioEditor } from "@stll/folio-core/controller/folioEditor";
import type { Layout } from "@stll/folio-core/layout-engine/types";
import {
  getEditorViewport,
  scrollEditorTo,
} from "@stll/folio-core/paged-layout/editorScrollRoot";
import { fitWidthZoom } from "@stll/folio-core/paged-layout/fitWidthZoom";
import {
  computeScrollPageInfo,
  updateScrollPageTotal,
} from "@stll/folio-core/paged-layout/scrollPageInfo";
import type { ScrollPageInfo } from "@stll/folio-core/paged-layout/scrollPageInfo";
import {
  getScrollTopForZoomAnchor,
  getViewportCenterZoomAnchorForZoomChange,
} from "@stll/folio-core/paged-layout/zoomScrollAnchor";
import type { ViewportCenterZoomAnchor } from "@stll/folio-core/paged-layout/zoomScrollAnchor";

import {
  DEFAULT_PAGE_GAP,
  VIEWPORT_PADDING_TOP,
} from "../../paged-editor/PagedEditor";
import type { PagedEditorRef } from "../../paged-editor/PagedEditor";
import type { DocxEditorProps } from "../DocxEditor.props";

const PAGE_INFO_FADE_MS = 600;

export type UseZoomAndPageInfoArgs = {
  onPagesChange?: DocxEditorProps["onPagesChange"];
  scrollContainerRef: RefObject<HTMLDivElement | null>;
  scrollContainer: HTMLDivElement | null;
  pagedEditorRef: RefObject<PagedEditorRef | null>;
  editorController: Pick<FolioEditor, "getLayout" | "on"> | null;
  /**
   * Initial zoom on mount as a number (1 = 100%), or `"fit-width"` to size the
   * page to the scroll container's width and keep it fit as the container
   * resizes. A later zoom by hand or `setZoom` ends the fit.
   */
  initialZoom: number | "fit-width";
};

export type UseZoomAndPageInfoReturn = {
  zoom: number;
  isInitialFitPending: boolean;
  /** Stable ref that mirrors `zoom` for use in callbacks that need the
   *  current zoom without re-binding (e.g., scroll handlers). */
  zoomRef: RefObject<number>;
  /**
   * Set a new zoom level. Captures the viewport center so the editor
   * re-anchors after the layout reflows.
   */
  setZoomWithViewportAnchor: (zoom: number) => void;
  scrollPageInfo: ScrollPageInfo;
  handlePagesLayout: (layout: Layout, documentIdentity: string) => void;
  /** Recompute current/total page indicators from the live scroll position. */
  updateScrollPageInfo: (scrollContainer: HTMLDivElement) => void;
  /** Hide the page indicator overlay after a short delay. */
  scheduleScrollPageInfoFade: () => void;
};

export function useZoomAndPageInfo({
  onPagesChange,
  scrollContainerRef,
  scrollContainer: scrollContainerEl,
  pagedEditorRef,
  editorController,
  initialZoom,
}: UseZoomAndPageInfoArgs): UseZoomAndPageInfoReturn {
  const fitToWidth = initialZoom === "fit-width";
  const [resolvedZoom, setZoom] = useState(
    typeof initialZoom === "number" ? initialZoom : null,
  );
  const zoom = resolvedZoom ?? 1;
  const zoomRef = useRef(zoom);
  const pendingZoomAnchorRef = useRef<ViewportCenterZoomAnchor | null>(null);

  const [scrollPageInfo, setScrollPageInfo] = useState<
    ScrollPageInfo & { documentIdentity?: string }
  >({
    currentPage: 1,
    totalPages: 1,
    visible: false,
  });
  const { currentPage, totalPages, documentIdentity } = scrollPageInfo;
  const reportPages = useEffectEvent((current: number, total: number) => {
    onPagesChange?.({ current, total });
  });
  useEffect(() => {
    if (documentIdentity !== undefined) reportPages(currentPage, totalPages);
  }, [documentIdentity, currentPage, totalPages]);

  const scrollFadeTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const scheduleScrollPageInfoFade = useCallback(() => {
    if (scrollFadeTimerRef.current) {
      clearTimeout(scrollFadeTimerRef.current);
    }
    scrollFadeTimerRef.current = setTimeout(() => {
      setScrollPageInfo((prev) => ({ ...prev, visible: false }));
    }, PAGE_INFO_FADE_MS);
  }, []);

  const measure = useCallback(
    (layout: Layout, container: HTMLDivElement) =>
      computeScrollPageInfo({
        pageHeights: layout.pages,
        scrollTop: container.scrollTop,
        clientHeight: getEditorViewport(container).height,
        zoom: zoomRef.current,
        viewportPaddingTop: VIEWPORT_PADDING_TOP,
        pageGap: DEFAULT_PAGE_GAP,
      }),
    [],
  );

  // A scroll can land after the pipeline published a new layout, before
  // the editor has committed that layout's document identity.
  const committed = useRef<{ layout: Layout; identity: string } | null>(null);
  const handlePagesLayout = useCallback(
    (layout: Layout, identity: string) => {
      committed.current = { layout, identity };
      if (layout.pages.length === 0) return;
      const container = scrollContainerRef.current;
      const info = container && measure(layout, container);
      setScrollPageInfo((previous) => {
        if (!info && previous.documentIdentity !== identity) return previous;
        const pages =
          info ?? updateScrollPageTotal(previous, layout.pages.length);
        if (
          previous.documentIdentity === identity &&
          previous.currentPage === pages.currentPage &&
          previous.totalPages === pages.totalPages
        )
          return previous;
        return { ...previous, ...pages, documentIdentity: identity };
      });
    },
    [measure, scrollContainerRef],
  );

  const updateScrollPageInfo = useCallback(
    (scrollContainer: HTMLDivElement) => {
      const layout = pagedEditorRef.current?.getLayout();
      if (!layout || layout !== committed.current?.layout) return;
      const info = measure(layout, scrollContainer);
      if (!info) return;
      setScrollPageInfo((previous) =>
        previous.visible &&
        previous.currentPage === info.currentPage &&
        previous.totalPages === info.totalPages
          ? previous
          : { ...previous, ...info, visible: true },
      );
    },
    [measure, pagedEditorRef],
  );

  useEffect(() => {
    if (!pagedEditorRef.current) {
      committed.current = null;
      return;
    }
    const snapshot = committed.current;
    if (
      snapshot &&
      scrollContainerEl &&
      zoomRef.current === zoom &&
      snapshot.layout === pagedEditorRef.current.getLayout()
    ) {
      handlePagesLayout(snapshot.layout, snapshot.identity);
    }
  }, [scrollContainerEl, zoom, handlePagesLayout, pagedEditorRef]);

  const applyZoomWithViewportAnchor = useCallback(
    (nextZoom: number) => {
      const currentZoom = zoomRef.current;
      const scrollContainer = scrollContainerRef.current;
      const previousAnchor = pendingZoomAnchorRef.current;

      pendingZoomAnchorRef.current = scrollContainer
        ? getViewportCenterZoomAnchorForZoomChange({
            clientHeight: getEditorViewport(scrollContainer).height,
            currentZoom,
            nextZoom,
            pendingAnchor: previousAnchor,
            scrollTop: scrollContainer.scrollTop,
          })
        : null;

      zoomRef.current = nextZoom;
      setZoom(nextZoom);
    },
    [scrollContainerRef],
  );

  // Whether the zoom still follows the container's width. A zoom from anywhere
  // else ends that; only a new "fit-width" from the host starts it again, not
  // a new container or document.
  const followsWidthRef = useRef(fitToWidth);
  useLayoutEffect(() => {
    followsWidthRef.current = fitToWidth;
  }, [fitToWidth]);
  const setZoomWithViewportAnchor = useCallback(
    (nextZoom: number) => {
      followsWidthRef.current = false;
      applyZoomWithViewportAnchor(nextZoom);
    },
    [applyZoomWithViewportAnchor],
  );

  useLayoutEffect(() => {
    zoomRef.current = zoom;
  }, [zoom]);

  useLayoutEffect(() => {
    const anchor = pendingZoomAnchorRef.current;
    if (!anchor) {
      return;
    }
    pendingZoomAnchorRef.current = null;
    if (anchor.zoom === zoom) {
      return;
    }
    const scrollContainer = scrollContainerRef.current;
    if (!scrollContainer) {
      return;
    }
    const nextScrollTop = getScrollTopForZoomAnchor(anchor, zoom);
    scrollEditorTo(scrollContainer, {
      top: nextScrollTop,
      behavior: "instant",
    });
    updateScrollPageInfo(scrollContainer);
    scheduleScrollPageInfoFade();
  }, [
    zoom,
    scheduleScrollPageInfoFade,
    updateScrollPageInfo,
    scrollContainerRef,
  ]);

  // Subscribe when the callback ref publishes the committed scroll container.
  useEffect(() => {
    if (!scrollContainerEl) {
      return;
    }
    const handleScroll = () => {
      updateScrollPageInfo(scrollContainerEl);
      scheduleScrollPageInfoFade();
    };
    scrollContainerEl.addEventListener("scroll", handleScroll, {
      passive: true,
    });
    return () => {
      scrollContainerEl.removeEventListener("scroll", handleScroll);
      if (scrollFadeTimerRef.current) {
        clearTimeout(scrollFadeTimerRef.current);
      }
    };
  }, [scrollContainerEl, scheduleScrollPageInfoFade, updateScrollPageInfo]);

  // Resolve the initial fit against the first completed layout, even if the
  // document waits on fonts. Subsequent fits follow container resizes so edits
  // do not override a manual zoom. Reserve the widest scrollbar gutter so
  // fitting cannot make the scrollbar toggle repeatedly.
  useLayoutEffect(() => {
    if (!fitToWidth || !scrollContainerEl || !editorController) {
      return undefined;
    }
    let rafId = 0;
    let reservedEdge = 0;
    let hasFitted = false;
    const applyFit = (pageWidth: number) => {
      if (!followsWidthRef.current) {
        return;
      }
      const fit = fitWidthZoom({
        offsetWidth: scrollContainerEl.offsetWidth,
        clientWidth: scrollContainerEl.clientWidth,
        pageWidth,
        reservedEdge,
      });
      reservedEdge = fit.reservedEdge;
      if (fit.zoom === null) {
        return;
      }
      const fittedZoom = fit.zoom;
      hasFitted = true;
      // Guard against a redundant zoom set (which would re-anchor the scroll)
      // and sub-percent jitter.
      if (Math.abs(fittedZoom - zoomRef.current) > 0.005) {
        applyZoomWithViewportAnchor(fittedZoom);
      } else {
        // A wide container can have a valid fit of 100%, the provisional
        // value. Resolve it so the fitted page can replace the loading sheet.
        setZoom((previous) => previous ?? fittedZoom);
      }
    };
    const fitCurrentLayout = () => {
      applyFit(editorController.getLayout()?.pages.at(0)?.size.w ?? 0);
    };
    const unsubscribe = editorController.on("layoutComplete", (layout) => {
      if (!hasFitted) {
        applyFit(layout.pages.at(0)?.size.w ?? 0);
      }
    });
    const observer = new ResizeObserver(() => {
      cancelAnimationFrame(rafId);
      rafId = requestAnimationFrame(fitCurrentLayout);
    });
    observer.observe(scrollContainerEl);
    fitCurrentLayout();
    return () => {
      unsubscribe();
      cancelAnimationFrame(rafId);
      observer.disconnect();
    };
  }, [
    fitToWidth,
    scrollContainerEl,
    editorController,
    applyZoomWithViewportAnchor,
  ]);

  return {
    zoom,
    isInitialFitPending: fitToWidth && resolvedZoom === null,
    zoomRef,
    setZoomWithViewportAnchor,
    scrollPageInfo,
    handlePagesLayout,
    updateScrollPageInfo,
    scheduleScrollPageInfoFade,
  };
}
