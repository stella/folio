import type { Document } from "../../model/document";
import { orphanRootCommentIds, survivingComments } from "../comments";

/** Classify the fixture's anchored roots using the parser's coverage rule.
 * The parser round trip itself is covered in commentRetirementAcrossReload.
 */
export const withClassifiedAnchors = (fixture: Document): Document => {
  const orphaned = orphanRootCommentIds(fixture);
  const document = structuredClone(fixture);
  const roots = (document.package.document.comments ?? []).filter(
    ({ id, parentId, anchorKind }) =>
      parentId === undefined && anchorKind !== "point" && !orphaned.has(id),
  );
  for (const root of roots) root.anchorKind = "range";
  const surviving = new Set(survivingComments(document).map(({ id }) => id));
  for (const root of roots)
    if (!surviving.has(root.id)) root.anchorKind = "point";
  return document;
};
