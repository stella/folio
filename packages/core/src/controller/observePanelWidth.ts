type PanelWidthOptions = {
  row: HTMLElement;
  scrollContainer: HTMLElement | null;
  onWidth: (width: number) => void;
};

/** Measure before first paint. Later scrollbar reads can force layout while
 * the browser is still delivering sizes, so coalesce them into the next frame. */
export function observePanelWidth({
  row,
  scrollContainer,
  onWidth,
}: PanelWidthOptions) {
  const measure = () => {
    const scrollbar = scrollContainer
      ? scrollContainer.offsetWidth - scrollContainer.clientWidth
      : 0;
    onWidth(Math.max(0, row.clientWidth - scrollbar));
  };
  measure();
  let frame: number | undefined;
  const observer = new ResizeObserver(() => {
    if (frame !== undefined) return;
    frame = requestAnimationFrame(() => {
      frame = undefined;
      measure();
    });
  });
  observer.observe(row);
  if (scrollContainer) observer.observe(scrollContainer);
  return () => {
    observer.disconnect();
    if (frame !== undefined) cancelAnimationFrame(frame);
  };
}
