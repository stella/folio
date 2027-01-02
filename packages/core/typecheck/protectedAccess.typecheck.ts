import type { CanonicalSession } from "../src/canonical/canonicalSession";
import type { FolioEditor } from "../src/controller/folioEditor";
import type { ReadonlyDocument } from "../src/types/documentModel";

// Total over both exported APIs. New operations must be classified before they ship.
export const editorAccess = {
  getDocx: "save",
  loadDocument: "load",
  loadDocx: "load",
  ensureView: "read",
  ensureViewIfLoaded: "read",
  isViewRequested: "read",
  getState: "read",
  getView: "read",
  getDocument: "read",
  updateCanonicalInputLifecycle: "edit",
  applyCanonicalStoryHistory: "edit",
  applyCanonicalComment: "edit",
  applyCanonicalSectionProperties: "edit",
  applyCanonicalOperations: "edit",
  getCanonicalStorySelection: "read",
  getCanonicalStoryProjection: "read",
  replaceCanonicalStoryText: "edit",
  applyCanonicalStoryStructure: "edit",
  cutCanonicalStory: "edit",
  pasteCanonicalStory: "edit",
  decideCanonicalStoryCommand: "read",
  decideCanonicalStoryPaste: "read",
  noteCanonicalStoryView: "read",
  isCanonicalSaveCurrent: "save",
  markCanonicalSaved: "save",
  hasCanonicalPendingChanges: "read",
  observeCanonicalSaves: "save",
  captureCanonicalSave: "save",
  applyCanonicalDocumentOperations: "edit",
  undoCanonicalDocumentOperations: "edit",
  getCanonicalComments: "read",
  getCanonicalCommittedVersion: "read",
  getCanonicalDocument: "read",
  setCanonicalMode: "edit",
  resolveCanonicalRevisions: "edit",
  resolveCanonicalSuggestion: "edit",
  focus: "read",
  blur: "read",
  isFocused: "read",
  executeCommand: "edit",
  undo: "edit",
  redo: "edit",
  canUndo: "read",
  canRedo: "read",
  setSelection: "read",
  setNodeSelection: "read",
  setCellSelection: "read",
  scrollToSelection: "read",
  editorPositionAt: "read",
  getAnonymizationHighlights: "read",
  insertField: "edit",
  updateFields: "edit",
  autocomplete: "edit",
  getLayout: "read",
  getPositionPage: "read",
  relayout: "read",
  on: "read",
} as const satisfies Record<
  keyof FolioEditor,
  "read" | "edit" | "save" | "load"
>;

export const sessionAccess = {
  isProtected: "read",
  hasMutationOps: "read",
  attachMutationOps: "read",
  sourceMintedParaIds: "read",
  lockAdmission: "read",
  fork: "save",
  committedDocument: "read",
  getCommittedComments: "read",
  editingMode: "read",
  setMode: "edit",
  hasStyle: "read",
  freshBlockIds: "read",
  suggestionRevisions: "read",
  document: "read",
  retiredHeaderFooters: "read",
  captureSaveSnapshot: "save",
  beginSaveBaseline: "save",
  completeSaveBaseline: "save",
  projection: "read",
  selection: "read",
  recordStorySelection: "read",
  storySelection: "read",
  reservedBlockIds: "read",
  idLease: "read",
  adoptIdLease: "edit",
  extendIdLease: "edit",
  version: "read",
  canUndo: "read",
  canRedo: "read",
  isComposing: "read",
  breakUndoGroup: "read",
  beginComposition: "edit",
  endComposition: "read",
  prepareReplace: "edit",
  prepareCellSelectionStructure: "edit",
  prepareIntent: "edit",
  prepareIntents: "edit",
  prepareOps: "edit",
  beginVerifiedOperationStaging: "edit",
  prepareDerivedUpdate: "edit",
  prepareSplit: "edit",
  prepareJoin: "edit",
  prepareResolve: "edit",
  prepareSuggestion: "edit",
  projectStory: "read",
  prepareBatches: "edit",
  prepareOperations: "edit",
  onHistoryDrop: "read",
  onCommitted: "read",
  prepareRemote: "edit",
  prepareReturnedText: "edit",
  prepareUndo: "edit",
  prepareRedo: "edit",
} as const satisfies Record<
  keyof CanonicalSession,
  "read" | "edit" | "save" | "load"
>;

type CanonicalSaveSnapshot = ReturnType<
  CanonicalSession["captureSaveSnapshot"]
>;

type DocumentInput =
  | ReadonlyDocument
  | CanonicalSession
  | CanonicalSaveSnapshot
  | { document: ReadonlyDocument }
  | { snapshot: CanonicalSaveSnapshot }
  | { doc: ReadonlyDocument };
type DocumentFunctions<M> = {
  [K in keyof M]: M[K] extends (...args: infer A) => unknown
    ? Extract<A[number], DocumentInput> extends never
      ? never
      : K
    : never;
}[keyof M];
type PublicDocumentFunction =
  | Extract<
      keyof typeof import("../src/docx/serializer/documentSerializer"),
      `serializeDocumentBody${string}`
    >
  | DocumentFunctions<typeof import("@stll/docx-core")>
  | DocumentFunctions<typeof import("@stll/docx-core/ops")>
  | DocumentFunctions<typeof import("../src/index")>
  | DocumentFunctions<typeof import("../src/prosemirror/index")>
  | DocumentFunctions<typeof import("../src/redline")>
  | DocumentFunctions<typeof import("../src/docx/paragraphPropertySource")>
  | DocumentFunctions<typeof import("../src/types/documentModel")>
  | DocumentFunctions<typeof import("../src/server")>
  | DocumentFunctions<typeof import("../src/docx/index")>
  | DocumentFunctions<typeof import("../src/docx/rezip")>
  | DocumentFunctions<typeof import("../src/docx/canonicalSave")>
  | DocumentFunctions<typeof import("../src/docx/selectiveSave")>
  | DocumentFunctions<
      typeof import("../src/docx/serializer/documentSerializer")
    >
  | DocumentFunctions<typeof import("../src/canonical/canonicalSession")>
  | DocumentFunctions<typeof import("../src/markdown/index")>
  | DocumentFunctions<typeof import("../src/content-controls/index")>
  | DocumentFunctions<typeof import("../src/prosemirror/conversion/index")>
  | DocumentFunctions<typeof import("../src/watermark/index")>
  | DocumentFunctions<typeof import("../src/ai-edits/index")>;

export const standaloneAccess = {
  assignDocumentParagraphPropertySourceContract: "read",
  cloneDocumentWithParagraphPropertySources: "copy",
  copyDocumentParagraphPropertySourceContract: "read",
  copyDocumentParagraphPropertySources: "read",
  getDocumentParagraphPropertySourceContract: "read",
  inspectParagraphSourceIdentity: "read",
  paragraphPropertySourceBelongsToDocument: "read",
  readModel: "read",
  adjacentEditorParagraphGroups: "read",
  allocateCommentAnchorIds: "read",
  applyBatch: "edit",
  applyClientBatch: "edit",
  applyClientBatches: "edit",
  applyDocumentBatches: "edit",
  applyDocumentOp: "edit",
  applyDocumentOpEnvelope: "edit",
  applyDocumentOps: "edit",
  assertSectionCarriersMatchModel: "read",
  assertValidDocumentModel: "read",
  attemptSelectiveSave: "save",
  beginTrackedInsertionCompilation: "read",
  blockCommentRetirement: "read",
  captureStoryParts: "read",
  changeListFormat: "edit",
  collectHeaderFooterUpdates: "save",
  combineEditEffects: "copy",
  combineEdits: "copy",
  commentDocumentIssue: "read",
  compileEditorIntent: "read",
  compileParagraphFormatIntents: "read",
  createAnnotationIds: "read",
  createBilingualDocument: "copy",
  createCanonicalSession: "copy",
  createCanonicalSessionTaking: "copy",
  createClient: "copy",
  createDeferredCanonicalSession: "copy",
  createDeferredCanonicalSessionTaking: "copy",
  createDocx: "save",
  createPendingSuggestionSourceSnapshot: "read",
  createSequencer: "copy",
  documentStories: "read",
  editorParagraphGroupAt: "read",
  editorParagraphGroups: "read",
  editorParagraphGroupsThroughTextBoxes: "read",
  editorPositionAtPhysicalPosition: "read",
  endnote: "read",
  ensureWatermarkHeaderCoverage: "edit",
  extractDocumentStyleSet: "read",
  findContentControl: "read",
  findContentControls: "read",
  findStoryBody: "read",
  freshCommentId: "read",
  fromProseDoc: "read",
  gapOutsideExhaustedComments: "read",
  getDocumentContentCount: "read",
  getDocumentParagraphCount: "read",
  getDocumentTableCount: "read",
  getDocumentWatermark: "read",
  hasDocumentContent: "read",
  hasDocumentSections: "read",
  hasModelDrivenPictureWatermark: "read",
  hasSectionProperties: "read",
  hasUnmaterializedHeaderFooter: "read",
  hasUnmaterializedHyperlinkBindings: "read",
  inspectDocumentStyles: "read",
  inspectDocxCompatibility: "read",
  inverseMeetingDocument: "read",
  isCanonicalProjectionTransaction: "read",
  isCommentExhausted: "read",
  leasedIdCensus: "read",
  locateParagraphThroughTextBoxes: "read",
  mergeDocumentContent: "copy",
  normalizeForOps: "copy",
  noteUsesCustomMark: "read",
  orphanRootCommentIds: "read",
  paragraphsThroughTextBoxes: "read",
  patchNotePartXml: "save",
  pendingSuggestionIdsIn: "read",
  physicalPositionAtEditorOffset: "read",
  planCounterRevisions: "read",
  planStyles: "read",
  planTrackedDeletion: "read",
  planTrackedReplace: "read",
  planWholeParagraphReplacement: "read",
  projectCanonicalStory: "read",
  publishCanonicalImageResources: "save",
  readBilingualDocument: "read",
  reconcileDocumentPartRelationships: "copy",
  referencedStyleIdsOf: "read",
  removeContentControl: "edit",
  repackDocx: "save",
  repackDocxFromRaw: "save",
  replaceStoryBody: "copy",
  replyToComment: "read",
  resolvedDocumentView: "copy",
  resolvedMarkupDocumentView: "copy",
  revisionIdDemand: "read",
  revisionInfosIn: "read",
  sectionCarrierParagraphs: "read",
  sectionPropertiesAt: "read",
  serializeCanonicalSave: "save",
  serializeDocument: "save",
  // These project a body to text without the parent Document or a package.
  serializeDocumentBody: "part",
  serializeDocumentBodyElement: "part",
  serializeDocumentPart: "save",
  serializeDocumentToDocx: "save",
  setContentControlContent: "edit",
  setContentControlValue: "edit",
  setDocumentWatermark: "edit",
  sharedSpaceIds: "read",
  sharedSpaceTaken: "read",
  storyBody: "read",
  storyLacksClosingParagraph: "read",
  suggestedCommentIds: "read",
  suggestedCommentOwnersInStory: "read",
  suggestionOwnersInStory: "read",
  suggestionRevisionIds: "read",
  suggestionRevisionInfos: "read",
  survivingComments: "read",
  tableCellBorderAndFillTargets: "read",
  textBoxContentsIn: "read",
  toMarkdown: "read",
  toMarkdownResult: "read",
  toProseDoc: "read",
  tryTrackedInsertionGroup: "read",
  validateDocumentModel: "read",
  validateOpsDocument: "read",
  withNotePartsFromSource: "save",
  withParagraphCopies: "copy",
  withParagraphRenderings: "copy",
  withTextBoxesClosed: "copy",
  withoutPendingSuggestions: "copy",
} as const satisfies Record<
  PublicDocumentFunction,
  "save" | "edit" | "copy" | "read" | "part"
>;

// A new package writer must be classified before this package can build.
type WithNewWriter = typeof import("../src/docx/rezip") & {
  writePackage: (document: ReadonlyDocument) => Promise<ArrayBuffer>;
};
type RequireClassified<K extends keyof typeof standaloneAccess> = K;
// @ts-expect-error -- writePackage has no entry in standaloneAccess.
export type MissingWriter = RequireClassified<DocumentFunctions<WithNewWriter>>;
