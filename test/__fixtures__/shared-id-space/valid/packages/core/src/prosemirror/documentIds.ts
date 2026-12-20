import type { Node } from "prosemirror-model";

import { createNumericIdAllocator } from "../docx/numericIdAllocator";
import { maxAnnotationIdInDoc } from "./plugins/revisionIds";

/** Ids for one document, drawn above every id it already holds. */
export const documentIds = (doc: Node): (() => number) => {
  const allocator = createNumericIdAllocator({
    space: "revision",
    firstId: maxAnnotationIdInDoc(doc) + 1,
  });
  return () => allocator.next();
};
