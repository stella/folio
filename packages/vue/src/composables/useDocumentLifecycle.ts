/**
 * Document-load lifecycle — bridges the `documentBuffer` / `document`
 * props to the editor's `loadDocumentBuffer` / `loadDocument` helpers,
 * resetting `sidebarAutoOpenedRef` on every swap so a freshly-loaded
 * doc gets the auto-open treatment. Also handles first-mount load.
 */

import { nextTick, onMounted, type Ref, watch } from "vue";

import type { Document } from "@stll/folio-core/types/document";
import type { DocxInput } from "@stll/folio-core/utils/docxInput";

export type UseDocumentLifecycleOptions = {
  documentBuffer: () => DocxInput | null;
  document: () => Document | null;
  loadDocumentBuffer: (buffer: DocxInput) => Promise<void>;
  loadDocument: (doc: Document) => void;
  cancelLoad?: () => void;
  sidebarAutoOpenedRef: Ref<boolean>;
};

export function useDocumentLifecycle(opts: UseDocumentLifecycleOptions) {
  async function loadBufferReset(buf: DocxInput) {
    opts.sidebarAutoOpenedRef.value = false;
    await opts.loadDocumentBuffer(buf);
  }

  function loadDocReset(doc: Document) {
    opts.sidebarAutoOpenedRef.value = false;
    opts.loadDocument(doc);
  }

  watch(opts.documentBuffer, (buf) => {
    if (buf) void loadBufferReset(buf);
    else if (!opts.document()) opts.cancelLoad?.();
  });

  watch(opts.document, (doc) => {
    if (doc) loadDocReset(doc);
    else if (!opts.documentBuffer()) opts.cancelLoad?.();
  });

  onMounted(async () => {
    await nextTick();
    const buffer = opts.documentBuffer();
    const doc = opts.document();
    if (buffer) await loadBufferReset(buffer);
    else if (doc) loadDocReset(doc);
  });
}
