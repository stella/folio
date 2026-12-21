import * as docxOps from "@stll/docx-core/ops";

import { lockViolationBetween } from "./canonicalLockGuard";
import { rebaseHistorySteps, remoteSelection } from "./canonicalRemoteHistory";
import { canonicalRevisionLocks } from "./canonicalRevisionLocks";

export type CanonicalMutationOps = {
  readonly applyDocumentBatches: typeof docxOps.applyDocumentBatches;
  readonly applyDocumentOp: typeof docxOps.applyDocumentOp;
  readonly applyDocumentOps: typeof docxOps.applyDocumentOps;
  readonly combineEdits: typeof docxOps.combineEdits;
  readonly compileEditorIntent: typeof docxOps.compileEditorIntent;
  readonly createEditorIntentIdAllocator: typeof docxOps.createEditorIntentIdAllocator;
  readonly inspectDocumentBatches: typeof docxOps.inspectDocumentBatches;
  readonly inverseMeetingDocument: typeof docxOps.inverseMeetingDocument;
  readonly lockViolationBetween: typeof lockViolationBetween;
  readonly canonicalRevisionLocks: typeof canonicalRevisionLocks;
  readonly rebaseHistorySteps: typeof rebaseHistorySteps;
  readonly remoteSelection: typeof remoteSelection;
};

export const DEFAULT_CANONICAL_MUTATION_OPS: CanonicalMutationOps = {
  applyDocumentBatches: (...args) => docxOps.applyDocumentBatches(...args),
  applyDocumentOp: (...args) => docxOps.applyDocumentOp(...args),
  applyDocumentOps: (...args) => docxOps.applyDocumentOps(...args),
  combineEdits: (...args) => docxOps.combineEdits(...args),
  compileEditorIntent: (...args) => docxOps.compileEditorIntent(...args),
  createEditorIntentIdAllocator: (...args) =>
    docxOps.createEditorIntentIdAllocator(...args),
  inspectDocumentBatches: (...args) => docxOps.inspectDocumentBatches(...args),
  inverseMeetingDocument: (...args) => docxOps.inverseMeetingDocument(...args),
  lockViolationBetween,
  canonicalRevisionLocks,
  rebaseHistorySteps,
  remoteSelection,
};
