import { EXTENSION_NS } from "@stll/docx-core/xml/namespaces";

/** Every namespace folio writes its own markup in starts with this. */
export const FOLIO_NAMESPACE_PREFIX = "urn:stella:folio:";

export const FOLIO_REVIEW_HISTORY_NAMESPACE: typeof EXTENSION_NS.folio =
  EXTENSION_NS.folio;
