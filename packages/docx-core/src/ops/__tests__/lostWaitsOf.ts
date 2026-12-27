import type { Document } from "../../model/document";
import { storyParagraphs } from "../blocks";
import { childNodes, type InlineNode } from "../leaves";
import { isTrackedWrapper } from "../review";

/** The changes the joins in the lists wait on, and those standing there. */
export const waitsIn = (lists: readonly (readonly InlineNode[])[]) => {
  const ids = new Set<number>();
  const names: number[] = [];
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (isTrackedWrapper(node) && node.resolutionJoins !== undefined) {
        ids.add(node.info.id);
        for (const { blockers } of node.resolutionJoins.deferredRemove ?? [])
          names.push(...blockers);
      }
      visit(childNodes(node) ?? []);
    }
  };
  for (const nodes of lists) visit(nodes);
  return { ids, names };
};

/** The changes joins of the body wait on that the document no longer holds. */
export const lostWaitsOf = (document: Document): number[] => {
  const { ids, names } = waitsIn(
    storyParagraphs(document.package.document).map(
      ({ paragraph }) => paragraph.content,
    ),
  );
  return names.filter((id) => !ids.has(id));
};
