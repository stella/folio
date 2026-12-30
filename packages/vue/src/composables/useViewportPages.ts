import { onScopeDispose, type Ref, ref, watch } from "vue";

import type { Layout } from "@stll/folio-core/layout-engine";
import { getEditorViewport } from "@stll/folio-core/paged-layout/editorScrollRoot";
import {
  computeScrollPageInfo,
  type ScrollPageInfo,
} from "@stll/folio-core/paged-layout/scrollPageInfo";

type ViewportPageOptions = {
  scrollRootRef: Ref<HTMLElement | null>;
  zoom: Ref<number>;
  layout: Ref<Layout | null>;
  onPagesChange: (pages: { current: number; total: number }) => void;
};

export function useViewportPages(opts: ViewportPageOptions) {
  const scrollPageInfo = ref<ScrollPageInfo>({
    currentPage: 1,
    totalPages: 1,
    visible: false,
  });
  let scrollFadeTimer: ReturnType<typeof setTimeout> | null = null;

  let measured = false;
  // A replacement may complete its first layout in the same Vue tick.
  watch(
    opts.layout,
    (layout) => {
      if (!layout) measured = false;
    },
    { flush: "sync" },
  );
  function refreshPageInfo(source: "layout" | "scroll") {
    const container = opts.scrollRootRef.value;
    const layout = opts.layout.value;
    if (!container || !layout) return;
    const info = computeScrollPageInfo({
      pageHeights: layout.pages,
      scrollTop: container.scrollTop,
      clientHeight: getEditorViewport(container).height,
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
    if (changed || !measured) {
      measured = true;
      opts.onPagesChange({ current: info.currentPage, total: info.totalPages });
    }
  }

  watch(
    [opts.layout, opts.zoom, opts.scrollRootRef],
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

  onScopeDispose(() => {
    if (scrollFadeTimer) clearTimeout(scrollFadeTimer);
  });

  return { scrollPageInfo, handleViewportScroll };
}
