import * as docxOps from "@stll/docx-core/ops";

import { lockViolationBetween } from "./canonicalLockGuard";
import { rebaseHistorySteps, remoteSelection } from "./canonicalRemoteHistory";
import { canonicalRevisionLocks } from "./canonicalRevisionLocks";

export type CanonicalMutationOps = {
  readonly applyClientBatches: typeof docxOps.applyClientBatches;
  readonly applyDocumentBatches: typeof docxOps.applyDocumentBatches;
  readonly applyDocumentOp: typeof docxOps.applyDocumentOp;
  readonly applyDocumentOps: typeof docxOps.applyDocumentOps;
  readonly combineEditEffects: typeof docxOps.combineEditEffects;
  readonly compileEditorIntent: typeof docxOps.compileEditorIntent;
  readonly compileParagraphFormatIntents: typeof docxOps.compileParagraphFormatIntents;
  readonly createEditorIntentIdAllocator: typeof docxOps.createEditorIntentIdAllocator;
  readonly inverseMeetingDocument: typeof docxOps.inverseMeetingDocument;
  readonly lockViolationBetween: typeof lockViolationBetween;
  readonly canonicalRevisionLocks: typeof canonicalRevisionLocks;
  readonly rebaseHistorySteps: typeof rebaseHistorySteps;
  readonly remoteSelection: typeof remoteSelection;
};

export const DEFAULT_CANONICAL_MUTATION_OPS: CanonicalMutationOps = {
  applyClientBatches: (...args) => docxOps.applyClientBatches(...args),
  applyDocumentBatches: (...args) => docxOps.applyDocumentBatches(...args),
  applyDocumentOp: (...args) => docxOps.applyDocumentOp(...args),
  applyDocumentOps: (...args) => docxOps.applyDocumentOps(...args),
  combineEditEffects: (...args) => docxOps.combineEditEffects(...args),
  compileEditorIntent: (...args) => docxOps.compileEditorIntent(...args),
  compileParagraphFormatIntents: (...args) =>
    docxOps.compileParagraphFormatIntents(...args),
  createEditorIntentIdAllocator: (...args) =>
    docxOps.createEditorIntentIdAllocator(...args),
  inverseMeetingDocument: (...args) => docxOps.inverseMeetingDocument(...args),
  lockViolationBetween,
  canonicalRevisionLocks,
  rebaseHistorySteps,
  remoteSelection,
};
