import type { FieldRun, TextRun } from "../layout-engine/types";

/** Whether a run shows its spaces at a line's edge, where others give them no width. */
export const paintsLineEdgeSpaces = (run: TextRun | FieldRun): boolean =>
  run.hyperlink !== undefined ||
  run.hidden === true ||
  (run.kind === "text" && run.templatePreview !== undefined) ||
  run.isInsertion === true ||
  run.isDeletion === true ||
  (run.commentIds ?? []).length > 0 ||
  run.textEffect !== undefined ||
  run.emphasisMark !== undefined;
