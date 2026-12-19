import { survivingComments } from "@stll/docx-core/ops";

import type { Document } from "../types/document";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { getAttributeByNamespaceUri, type XmlElement } from "./xmlParser";

const HISTORY_NAMESPACES = new Set([FOLIO_REVIEW_HISTORY_NAMESPACE]);
export const POINT_ANCHOR_ATTRIBUTE = "pointAnchor";
export const hasPointHistory = (element: XmlElement) =>
  getAttributeByNamespaceUri(
    element,
    HISTORY_NAMESPACES,
    POINT_ANCHOR_ATTRIBUTE,
  ) === "1";

// A point can enclose pending text. Treat every root as a range to ask
// which markers cover content, independently of their original intent.
export const coveredRoots = (document: Document) => {
  const body = document.package.document;
  const comments = (body.comments ?? []).map((comment) =>
    comment.parentId === undefined
      ? {
          id: comment.id,
          author: comment.author,
          content: comment.content,
          anchorKind: "range" as const,
        }
      : comment,
  );
  const ranges = {
    ...document,
    package: { ...document.package, document: { ...body, comments } },
  };
  return new Set(survivingComments(ranges).map(({ id }) => id));
};
