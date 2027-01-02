import { survivingComments } from "@stll/docx-core/ops";

import { revisionIdsIn } from "../ai-edits/read";
import type { DisplayMode } from "../managers/EditorModeManager";
import { readModel, type ReadonlyDocument } from "../types/documentModel";

export type ReviewState = {
  /** The view of the tracked changes on screen. */
  view: DisplayMode;
  /** Whether a tracked change stands in the body, a header, a footer or a note. */
  changes: boolean;
  /** Whether the document still holds a comment. */
  comments: boolean;
};

/** What of a review the document holds, whatever the view shows of it. */
export const readReviewState = (
  model: ReadonlyDocument,
  view: DisplayMode,
): ReviewState => {
  const document = readModel(model);
  const { package: parts } = document;
  // A change inside a comment's own text shows in no view of the pages. Nor does
  // a record inside `w:numPr`, kept as written for the file, which has no `info`.
  const { comments: _comments, ...body } = parts.document;
  const stories = [
    body,
    parts.headers,
    parts.footers,
    parts.footnotes,
    parts.endnotes,
  ];
  return {
    view,
    changes: revisionIdsIn(stories).size > 0,
    comments: survivingComments(document).length > 0,
  };
};
