import type { Node } from "prosemirror-model";

import * as allocators from "../docx/numericIdAllocator";
import { createNumericIdAllocator as makeIds } from "../docx/numericIdAllocator";
import { maxAnnotationIdInDoc } from "./plugins/revisionIds";

/** Ids for one document, drawn above every id it already holds. */
export const documentIds = (doc: Node): (() => number) => {
  const allocator = makeIds({
    space: "revision",
    firstId: maxAnnotationIdInDoc(doc) + 1,
  });
  return () => allocator.next();
};

/** The same through the namespace, and filling a binding of its own. */
export const bookmarkIds = (): (() => number) => {
  let allocator: ReturnType<typeof makeIds> | undefined;
  return () =>
    (allocator ??= allocators.createNumericIdAllocator({
      space: "bookmark",
      firstId: 0,
    })).next();
};
