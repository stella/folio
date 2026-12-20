import type { Layout } from "../layout-engine/types";

type DocumentPrintRequest = {
  pages: HTMLElement | null | undefined;
  getLayout: () => Layout | null | undefined;
  onFailure: () => void;
};

/** A deferred print must never pick up a replacement document or a later edit. */
export function requestDocumentPrint({
  pages,
  getLayout,
  onFailure,
}: DocumentPrintRequest): void {
  const layout = getLayout();
  if (!pages || !layout) {
    onFailure();
    return;
  }
  void import("./printPages")
    .then(({ printDocumentPages }) =>
      pages.isConnected && layout === getLayout()
        ? printDocumentPages(pages, layout.pages)
        : false,
    )
    .then((printed) => {
      if (!printed) onFailure();
      return undefined;
    }, onFailure);
}
