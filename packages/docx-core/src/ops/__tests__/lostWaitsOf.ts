import type { Document } from "../../model/document";
import { applyDocumentOp } from "../apply";
import { storyParagraphs } from "../blocks";
import { childNodes, type InlineNode } from "../leaves";
import { isTrackedWrapper } from "../review";
import { DOCUMENT_OP_TYPES, OP_STORIES, REVISION_DECISIONS } from "../types";

/** The changes the joins in the lists wait on, and those standing there. */
export const waitsIn = (lists: readonly (readonly InlineNode[])[]) => {
  const ids = new Set<number>();
  /** Each change with a join, and the changes it names. */
  const waiting = new Map<number, number[]>();
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (isTrackedWrapper(node) && node.resolutionJoins !== undefined) {
        ids.add(node.info.id);
        for (const { blockers } of node.resolutionJoins.deferredRemove ?? []) {
          waiting.set(node.info.id, [
            ...(waiting.get(node.info.id) ?? []),
            ...blockers,
          ]);
        }
      }
      visit(childNodes(node) ?? []);
    }
  };
  for (const nodes of lists) visit(nodes);
  return { ids, waiting };
};

const bodyWaits = (document: Document) =>
  waitsIn(
    storyParagraphs(document.package.document).map(
      ({ paragraph }) => paragraph.content,
    ),
  );

/**
 * The decisions refused on a change whose join waits on one the document no
 * longer holds. A deletion may leave such a name, and it
 * must not stop the changes left from being accepted or rejected.
 */
export const decisionsStoppedByLostWaits = (document: Document): string[] => {
  const { ids, waiting } = bodyWaits(document);
  return [...waiting].flatMap(([id, names]) =>
    names.every((name) => ids.has(name))
      ? []
      : Object.values(REVISION_DECISIONS).flatMap((decision) => {
          const result = applyDocumentOp(document, {
            type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
            story: OP_STORIES.MAIN,
            revisionIds: [id],
            decision,
          });
          return result.isErr()
            ? [`${decision} ${id}: ${result.error.message}`]
            : [];
        }),
  );
};
