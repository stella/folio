import { setEditorScrollInset } from "../paged-layout/editorScrollRoot";

/**
 * Where the toolbar stands: in a row of its own above the document, or over
 * the document, which then scrolls beneath it.
 */
export type ToolbarPlacement = "row" | "overlay";

/** Height the toolbar covers. Unset until measured, so the row layout holds. */
const INSET_PROPERTY = "--folio-toolbar-inset";
/** Room a scrollbar takes at either side, which the toolbar leaves free. The
 *  side is the browser's choice, not the writing direction's. */
const LEFT_PROPERTY = "--folio-toolbar-scrollbar-left";
const RIGHT_PROPERTY = "--folio-toolbar-scrollbar-right";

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
  /** An empty value removes the property. */
  const write = (inset: string, left: string, right: string) => {
    host.style.setProperty(INSET_PROPERTY, inset);
    host.style.setProperty(LEFT_PROPERTY, left);
    host.style.setProperty(RIGHT_PROPERTY, right);
  };
  const measure = () => {
    // Neither adapter's scroll container has a border: what is left is scrollbar.
    const { offsetWidth, clientWidth, clientLeft } = scrollContainer;
    const inset = frame.offsetHeight;
    write(
      `${inset}px`,
      `${clientLeft}px`,
      `${offsetWidth - clientWidth - clientLeft}px`,
    );
    setEditorScrollInset(scrollContainer, inset);
  };
  measure();
  let pending = 0;
  const observer = new ResizeObserver(() => {
    pending ||= requestAnimationFrame(() => {
      pending = 0;
      measure();
    });
  });
  observer.observe(frame);
  observer.observe(scrollContainer);
  return () => {
    observer.disconnect();
    cancelAnimationFrame(pending);
    write("", "", "");
    setEditorScrollInset(scrollContainer, 0);
  };
}
