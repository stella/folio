import assert from "node:assert/strict";

import { FolioDocxReviewer } from "../packages/core/src/ai-edits/headless";

/** Read the saved package from scratch, including parts the live model retired. */
export const checkSavedDecisions = async (
  reviewer: FolioDocxReviewer,
  action: "accept" | "reject",
) => {
  if (action === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  const live = reviewer.getChanges();
  const reopened = await FolioDocxReviewer.fromBuffer(
    await reviewer.toBuffer(),
  );
  assert.deepEqual(reopened.getChanges(), live, action);
};
