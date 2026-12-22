import type { ParagraphAbsorption } from "@stll/docx-core/ops";

import {
  JOIN_CAUSES,
  joinedParagraphIdentity,
} from "../ai-edits/paragraphIdentity";
import type { FolioAIEditAppliedOperation } from "../ai-edits/types";
import type { FolioDocumentOperation } from "../document-operations";

type JoinedReceiptOptions = {
  absorptions: readonly ParagraphAbsorption[] | undefined;
  operations: readonly FolioDocumentOperation[];
  applied: ReadonlyMap<string, FolioAIEditAppliedOperation>;
};

/** A receipt names the first join that absorbed or kept its addressed paragraph. */
export const addJoinedParagraphReceipts = ({
  absorptions,
  operations,
  applied,
}: JoinedReceiptOptions): void => {
  if (!absorptions?.length) return;
  const firstJoin = new Map<string, ParagraphAbsorption>();
  for (const join of absorptions) {
    if (!firstJoin.has(join.absorbed)) firstJoin.set(join.absorbed, join);
    if (!firstJoin.has(join.survivor)) firstJoin.set(join.survivor, join);
  }
  for (const operation of operations) {
    const entry = applied.get(operation.id);
    if (
      entry === undefined ||
      entry.paragraphIdentity !== undefined ||
      !("blockId" in operation)
    )
      continue;
    const { blockId } = operation;
    const join = firstJoin.get(blockId);
    if (join === undefined) continue;
    // Another operation made this join: it is a join wherever it names.
    entry.paragraphIdentity = joinedParagraphIdentity({
      cause: JOIN_CAUSES.JOIN,
      blockId: join.survivor,
      retiredBlockId: join.absorbed,
    });
  }
};
