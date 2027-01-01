import { setEditorScrollInset } from "../paged-layout/editorScrollRoot";

/**
 * Where the toolbar stands: in a row of its own above the document, or over
 * the document, which then scrolls beneath it.
 */
export type ToolbarPlacement = "row" | "overlay";

/** Height the toolbar covers. Unset until measured, so the row layout holds. */
export const TOOLBAR_INSET = "var(--folio-toolbar-inset, 0px)";

const INSET_PROPERTY = "--folio-toolbar-inset";
/** Width of a scrollbar that takes room, which the toolbar leaves free. */
const SCROLLBAR_PROPERTY = "--folio-toolbar-scrollbar";

type ToolbarOverlayOptions = {
  /** The box around the toolbar, its outer spacing included. */
  frame: HTMLElement;
  /** Ancestor of the toolbar and the document; it carries the measures. */
  host: HTMLElement;
  scrollContainer: HTMLElement;
};

/**
 * Keep the toolbar's measures on the host. The toolbar wraps, zooms and loads
 * late, so its height is read, never assumed. The first read comes before the
 * first paint; later ones wait for a frame, because writing the inset resizes
 * the document while the browser still delivers sizes.
 */
export function observeToolbarOverlay({
  frame,
  host,
  scrollContainer,
}: ToolbarOverlayOptions): () => void {
  const measure = () => {
    const styles = getComputedStyle(scrollContainer);
    const borders =
      (Number.parseFloat(styles.borderLeftWidth) || 0) +
      (Number.parseFloat(styles.borderRightWidth) || 0);
    const scrollbar = Math.max(
      0,
      scrollContainer.offsetWidth - scrollContainer.clientWidth - borders,
    );
    const inset = frame.offsetHeight;
    host.style.setProperty(INSET_PROPERTY, `${inset}px`);
    host.style.setProperty(SCROLLBAR_PROPERTY, `${scrollbar}px`);
    setEditorScrollInset(scrollContainer, inset, host);
  };
  measure();
  let pending: number | undefined;
  const observer = new ResizeObserver(() => {
    if (pending !== undefined) return;
    pending = requestAnimationFrame(() => {
      pending = undefined;
      measure();
    });
  });
  observer.observe(frame);
  observer.observe(scrollContainer);
  return () => {
    observer.disconnect();
    if (pending !== undefined) cancelAnimationFrame(pending);
    host.style.removeProperty(INSET_PROPERTY);
    host.style.removeProperty(SCROLLBAR_PROPERTY);
    setEditorScrollInset(scrollContainer, null, host);
  };
}
