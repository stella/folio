import type { Node as PMNode } from "prosemirror-model";

import { isPreservedAnnotationMarker } from "@stll/docx-core/ops";

import { expectPreservedXmlAttrs } from "./attrs";
import { PRESERVED_XML_NODE_NAME } from "./extensions/nodes/PreservedXmlExtension";
import { PRESERVED_XML_LEVELS } from "./schema/nodes";

/**
 * A proofing mark, permission bound or custom XML range bound kept between
 * runs: a position, like a bookmark, and no text a comment's range covers.
 * The engine's rule (`isPreservedAnnotationMarker`), so a comment over only
 * such marks and deleted words retires in the editor as it does there.
 */
export const isAnnotationMarkerNode = (node: PMNode): boolean => {
  if (node.type.name !== PRESERVED_XML_NODE_NAME) return false;
  const { xml, text, level, foldedListNumber } = expectPreservedXmlAttrs(node);
  return (
    level === PRESERVED_XML_LEVELS.inline &&
    isPreservedAnnotationMarker({ xml, text, foldedListNumber })
  );
};
