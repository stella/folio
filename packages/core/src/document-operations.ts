import { panic, TaggedError, type TaggedErrorClass } from "better-result";

import { sanitizeXmlCharacters, signaturePartyKey } from "@stll/docx-core";
import {
  isNumberingReference,
  NUMBER_FORMATS,
  paragraphNumberingReference,
  WORD_MAX_TABLE_COLUMNS,
} from "@stll/docx-core/model";

import type {
  FolioAIEditView,
  FolioReplacementBackground,
  FolioRevisionStamp,
  FolioWordDiffOptions,
} from "./ai-edits/applyTypes";
import { compileMarkdownTableRows } from "./ai-edits/markdownInsertion";
import type { FolioTableTemplates } from "./ai-edits/table-template";
import { TABLE_INSERTION_MODES } from "./ai-edits/tableInsertionModes";
import type {
  FolioAIBlockParagraphProperties,
  FolioAIEditAppliedOperation,
  FolioAIEditApplyMode,
  FolioAIEditNormalization,
  FolioAIEditOperation,
  FolioAIEditPrecondition,
  FolioAIEditReviewMeta,
  FolioAIEditSeverity,
  FolioAIEditSkippedOperation,
  FolioAIEditSnapshot,
  FolioAIInlineFormattingPatch,
  FolioAIListNumbering,
  FolioAINewListReference,
  FolioAIParagraphIndentation,
  FolioAIParagraphSpacing,
  FolioAISignatureParty,
  FolioAITextRangeHandle,
} from "./ai-edits/types";
import type { FolioUndefinedReferencePolicy } from "./ai-edits/undefinedReferences";
import { LIST_KINDS, type ListKind } from "./docx/listNumberingInstances";
import { outlineLevelFromAttrValue } from "./prosemirror/outlineLevelAttr";
import { findUnexpectedKey, isPlainObject } from "./strict-options";
import type {
  BreakContent,
  LineSpacingRule,
  OutlineLevel,
  ParagraphAlignment,
  TextFormatting,
} from "./types/document";
import {
  HIGHLIGHT_COLOR_VALUES,
  LINE_SPACING_RULE_VALUES,
  PARAGRAPH_ALIGNMENT_VALUES,
} from "./types/documentEnumValues";
import { CONTENT_HASH_128_PATTERN } from "./utils/contentHash128";
import { canonicalHexId } from "./utils/hexId";
import { isNoteReferenceMarker } from "./utils/noteReferenceLabels";

export const FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION = 1 as const;

// Both annotated, against the usual rule, for the reason given on
// `DISPLAY_PRIMITIVE_KINDS`: spreading a const tuple widens it to an array of
// the union, and the declaration emitter writes that union out member by member
// in an order that varies between builds. Naming the alias keeps
// `dist/**/*.d.ts` byte-reproducible, which `check:build-reproducibility`
// asserts and the API-surface gate reads.

/** Limit one insertion to the widest table that can be authored. */
export const FOLIO_MAX_TABLE_COLUMN_COUNT: number = WORD_MAX_TABLE_COLUMNS;

/** Direct paragraph-alignment values accepted by the operation contract. */
export const FOLIO_PARAGRAPH_ALIGNMENT_VALUES: readonly ParagraphAlignment[] =
  Object.freeze([...PARAGRAPH_ALIGNMENT_VALUES]);

type HighlightColor = NonNullable<TextFormatting["highlight"]>;

/** Named `w:highlight` values accepted by the operation contract. */
export const FOLIO_HIGHLIGHT_COLOR_VALUES: readonly HighlightColor[] =
  Object.freeze([...HIGHLIGHT_COLOR_VALUES]);

/** `w:spacing/@w:lineRule` values accepted by the operation contract. */
export const FOLIO_LINE_SPACING_RULE_VALUES: readonly LineSpacingRule[] =
  Object.freeze([...LINE_SPACING_RULE_VALUES]);

/** `w:br/@w:clear` values accepted on an authored hard page break. */
export const FOLIO_PAGE_BREAK_CLEAR_VALUES: readonly [
  "none",
  "left",
  "right",
  "all",
] = Object.freeze([
  "none",
  "left",
  "right",
  "all",
] as const satisfies readonly NonNullable<BreakContent["clear"]>[]);

export const FOLIO_DOCUMENT_OPERATION_TYPES: readonly [
  "replaceInBlock",
  "replaceRange",
  "commentOnRange",
  "formatRange",
  "insertAfterBlock",
  "insertBeforeBlock",
  "replaceBlock",
  "deleteBlock",
  "splitBlock",
  "mergeBlockWithNext",
  "setBlockParagraphProperties",
  "insertTable",
  "deleteTable",
  "commentOnBlock",
  "insertSignatureTable",
  "insertTableRow",
  "deleteTableRow",
  "insertTableColumn",
  "deleteTableColumn",
  "mergeTableCells",
  "splitTableCell",
  "deleteNote",
] = Object.freeze([
  "replaceInBlock",
  "replaceRange",
  "commentOnRange",
  "formatRange",
  "insertAfterBlock",
  "insertBeforeBlock",
  "replaceBlock",
  "deleteBlock",
  "splitBlock",
  "mergeBlockWithNext",
  "setBlockParagraphProperties",
  "insertTable",
  "deleteTable",
  "commentOnBlock",
  "insertSignatureTable",
  "insertTableRow",
  "deleteTableRow",
  "insertTableColumn",
  "deleteTableColumn",
  "mergeTableCells",
  "splitTableCell",
  "deleteNote",
] as const satisfies readonly FolioAIEditOperation["type"][]);

export const FOLIO_DOCUMENT_OPERATION_MODES: readonly [
  "direct",
  "tracked-changes",
  "suggested",
] = Object.freeze([
  "direct",
  "tracked-changes",
  "suggested",
] as const satisfies readonly FolioAIEditApplyMode[]);

export const FOLIO_DOCUMENT_OPERATION_STORIES: readonly [
  "main",
  "header",
  "footer",
  "footnote",
  "endnote",
] = Object.freeze(["main", "header", "footer", "footnote", "endnote"] as const);
export const FOLIO_DOCUMENT_OPERATION_PRECONDITIONS: readonly [
  "blockContentHash",
] = Object.freeze(["blockContentHash"] as const);
/**
 * Batch-level preconditions. `documentVersion` is an opaque host token (an
 * entity version id, a collaboration checkpoint) pinning the document the
 * batch was authored against; whoever knows the live version (an agent
 * bridge, a host applying the batch itself) compares it and skips the whole
 * batch with `documentVersionMismatch` when it differs. The core apply path
 * preserves the token but has no version to compare it to.
 */
export const FOLIO_DOCUMENT_OPERATION_BATCH_PRECONDITIONS: readonly [
  "documentVersion",
] = Object.freeze(["documentVersion"] as const);
export const FOLIO_DOCUMENT_OPERATION_BATCH_MODES: readonly [
  "best-effort",
  "atomic",
] = Object.freeze(["best-effort", "atomic"] as const);

export type FolioDocumentOperation = FolioAIEditOperation;
export type FolioDocumentOperationMode = FolioAIEditApplyMode;
export type FolioDocumentOperationPrecondition = FolioAIEditPrecondition;
export type FolioDocumentOperationType = FolioDocumentOperation["type"];

const parsedFolioDocumentOperationBatches = new WeakSet<object>();

// Suggested mode covers inline text/format edits and block/table structural
// operations whose revisions the serialization strip removes (see apply.ts).
// Comment ops (not tracked changes) and cell merge/split stay direct-and-tracked.
const DIRECT_AND_TRACKED_MODES = Object.freeze([
  "direct",
  "tracked-changes",
] as const satisfies readonly FolioDocumentOperationMode[]);
const DIRECT_TRACKED_AND_SUGGESTED_MODES = FOLIO_DOCUMENT_OPERATION_MODES;

export const FOLIO_DOCUMENT_OPERATION_MODES_BY_TYPE: Readonly<{
  readonly replaceInBlock: readonly ["direct", "tracked-changes", "suggested"];
  readonly replaceRange: readonly ["direct", "tracked-changes", "suggested"];
  readonly commentOnRange: readonly ["direct", "tracked-changes"];
  readonly formatRange: readonly ["direct", "tracked-changes", "suggested"];
  readonly insertAfterBlock: readonly [
    "direct",
    "tracked-changes",
    "suggested",
  ];
  readonly insertBeforeBlock: readonly [
    "direct",
    "tracked-changes",
    "suggested",
  ];
  readonly replaceBlock: readonly ["direct", "tracked-changes", "suggested"];
  readonly deleteBlock: readonly ["direct", "tracked-changes", "suggested"];
  readonly splitBlock: readonly ["direct", "tracked-changes"];
  readonly mergeBlockWithNext: readonly ["direct", "tracked-changes"];
  readonly setBlockParagraphProperties: readonly ["direct", "tracked-changes"];
  readonly insertTable: readonly ["direct", "tracked-changes"];
  readonly deleteTable: readonly ["direct", "tracked-changes"];
  readonly commentOnBlock: readonly ["direct", "tracked-changes"];
  readonly insertSignatureTable: readonly ["direct", "suggested"];
  readonly insertTableRow: readonly ["direct", "tracked-changes", "suggested"];
  readonly deleteTableRow: readonly ["direct", "tracked-changes", "suggested"];
  readonly insertTableColumn: readonly [
    "direct",
    "tracked-changes",
    "suggested",
  ];
  readonly deleteTableColumn: readonly [
    "direct",
    "tracked-changes",
    "suggested",
  ];
  readonly mergeTableCells: readonly ["direct", "tracked-changes"];
  readonly splitTableCell: readonly ["direct", "tracked-changes"];
  readonly deleteNote: readonly ["direct", "tracked-changes"];
}> = Object.freeze({
  replaceInBlock: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  replaceRange: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  commentOnRange: DIRECT_AND_TRACKED_MODES,
  formatRange: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  insertAfterBlock: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  insertBeforeBlock: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  replaceBlock: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  deleteBlock: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  splitBlock: DIRECT_AND_TRACKED_MODES,
  mergeBlockWithNext: DIRECT_AND_TRACKED_MODES,
  setBlockParagraphProperties: DIRECT_AND_TRACKED_MODES,
  insertTable: TABLE_INSERTION_MODES.insertTable,
  deleteTable: DIRECT_AND_TRACKED_MODES,
  commentOnBlock: DIRECT_AND_TRACKED_MODES,
  insertSignatureTable: TABLE_INSERTION_MODES.insertSignatureTable,
  insertTableRow: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  deleteTableRow: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  insertTableColumn: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  deleteTableColumn: DIRECT_TRACKED_AND_SUGGESTED_MODES,
  mergeTableCells: DIRECT_AND_TRACKED_MODES,
  splitTableCell: DIRECT_AND_TRACKED_MODES,
  deleteNote: DIRECT_AND_TRACKED_MODES,
} as const satisfies Readonly<
  Record<FolioDocumentOperationType, readonly FolioDocumentOperationMode[]>
>);

export type FolioDocumentOperationCapabilities = {
  readonly version: typeof FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;
  readonly operationTypes: typeof FOLIO_DOCUMENT_OPERATION_TYPES;
  readonly modes: typeof FOLIO_DOCUMENT_OPERATION_MODES;
  readonly modesByOperationType: typeof FOLIO_DOCUMENT_OPERATION_MODES_BY_TYPE;
  readonly batchModes: typeof FOLIO_DOCUMENT_OPERATION_BATCH_MODES;
  readonly dryRun: true;
  readonly preconditions: typeof FOLIO_DOCUMENT_OPERATION_PRECONDITIONS;
  readonly batchPreconditions: typeof FOLIO_DOCUMENT_OPERATION_BATCH_PRECONDITIONS;
  readonly stories: typeof FOLIO_DOCUMENT_OPERATION_STORIES;
};

const DOCUMENT_OPERATION_CAPABILITIES = Object.freeze({
  version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  operationTypes: FOLIO_DOCUMENT_OPERATION_TYPES,
  modes: FOLIO_DOCUMENT_OPERATION_MODES,
  modesByOperationType: FOLIO_DOCUMENT_OPERATION_MODES_BY_TYPE,
  batchModes: FOLIO_DOCUMENT_OPERATION_BATCH_MODES,
  dryRun: true,
  preconditions: FOLIO_DOCUMENT_OPERATION_PRECONDITIONS,
  batchPreconditions: FOLIO_DOCUMENT_OPERATION_BATCH_PRECONDITIONS,
  stories: FOLIO_DOCUMENT_OPERATION_STORIES,
} as const satisfies FolioDocumentOperationCapabilities);

export const getFolioDocumentOperationCapabilities =
  (): FolioDocumentOperationCapabilities => DOCUMENT_OPERATION_CAPABILITIES;

const includesDocumentOperationMode = (
  supportedModes: readonly FolioDocumentOperationMode[],
  mode: FolioDocumentOperationMode,
): boolean => supportedModes.includes(mode);

export const isFolioDocumentOperationModeSupported = (
  operationType: FolioDocumentOperationType,
  mode: FolioDocumentOperationMode,
): boolean => {
  // A plain indexed lookup resolves "__proto__" / "constructor" / "toString"
  // to an inherited Object.prototype member instead of undefined — an
  // untrusted `operationType` string must be checked as an own property
  // first, or the `.includes` call below throws on that non-array value.
  if (!Object.hasOwn(FOLIO_DOCUMENT_OPERATION_MODES_BY_TYPE, operationType)) {
    return false;
  }
  const supportedModes = FOLIO_DOCUMENT_OPERATION_MODES_BY_TYPE[operationType];
  return includesDocumentOperationMode(supportedModes, mode);
};

export const isSupportedFolioDocumentOperationVersion = (
  value: unknown,
): value is typeof FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION =>
  value === FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;

const UnsupportedFolioDocumentOperationVersionErrorBase: TaggedErrorClass<"UnsupportedFolioDocumentOperationVersionError"> =
  TaggedError("UnsupportedFolioDocumentOperationVersionError");

export class UnsupportedFolioDocumentOperationVersionError extends UnsupportedFolioDocumentOperationVersionErrorBase<{
  message: string;
  receivedVersion: unknown;
}> {}

const InvalidFolioDocumentOperationBatchErrorBase: TaggedErrorClass<"InvalidFolioDocumentOperationBatchError"> =
  TaggedError("InvalidFolioDocumentOperationBatchError");

export class InvalidFolioDocumentOperationBatchError extends InvalidFolioDocumentOperationBatchErrorBase<{
  message: string;
  path: string;
  reason: string;
}> {}

export const assertSupportedFolioDocumentOperationVersion = (
  value: unknown,
): typeof FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION => {
  if (isSupportedFolioDocumentOperationVersion(value)) {
    return value;
  }
  throw new UnsupportedFolioDocumentOperationVersionError({
    message: "Unsupported document operation contract version.",
    receivedVersion: value,
  });
};

/** Batch-level guard; see {@link FOLIO_DOCUMENT_OPERATION_BATCH_PRECONDITIONS}. */
export type FolioDocumentOperationBatchPrecondition = {
  readonly documentVersion: string;
};

export type FolioDocumentOperationBatch = {
  readonly version: typeof FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;
  readonly operations: readonly FolioDocumentOperation[];
  readonly mode?: FolioDocumentOperationMode;
  readonly atomic?: boolean;
  readonly dryRun?: boolean;
  readonly precondition?: FolioDocumentOperationBatchPrecondition;
  /** Opt in to refusing edits that touch another author's pending revision. */
  readonly existingRevisions?: (typeof FOLIO_EXISTING_REVISION_POLICIES)[number];
};

export const FOLIO_EXISTING_REVISION_POLICIES: readonly [
  "allow",
  "refuse-cross-author",
] = ["allow", "refuse-cross-author"];

type FolioMarkdownTableInput = Omit<
  Extract<FolioDocumentOperation, { type: "insertTable" }>,
  "rows"
> & { textFormat: "markdown"; text: string; rows?: never };

/** Versioned input before parsing normalizes Markdown tables to cell rows. */
export type FolioDocumentOperationBatchInput = Omit<
  FolioDocumentOperationBatch,
  "operations"
> & {
  readonly operations: readonly (
    FolioDocumentOperation | FolioMarkdownTableInput
  )[];
};

/**
 * Operations that remove or rewrite a whole block. A batch applied against a
 * snapshot the caller did not hand in (an agent tool, a fresh read at apply
 * time) carries each one's read as `precondition.blockContentHash`; without
 * it, a block that changed after the read is deleted or overwritten unseen.
 */
export const FOLIO_GUARDED_BLOCK_OPERATION_TYPES: readonly [
  "replaceBlock",
  "deleteBlock",
  "mergeBlockWithNext",
] = Object.freeze([
  "replaceBlock",
  "deleteBlock",
  "mergeBlockWithNext",
] as const satisfies readonly FolioDocumentOperationType[]);

export type FolioGuardedBlockOperationType =
  (typeof FOLIO_GUARDED_BLOCK_OPERATION_TYPES)[number];

type WithBlockGuard<Operation> = Operation extends {
  readonly type: FolioGuardedBlockOperationType;
}
  ? Operation & { readonly precondition: FolioDocumentOperationPrecondition }
  : Operation;

/** An operation as the guarded contract accepts it: see {@link FOLIO_GUARDED_BLOCK_OPERATION_TYPES}. */
export type FolioGuardedDocumentOperation =
  WithBlockGuard<FolioDocumentOperation>;

/** A batch whose every guarded operation names the block content it read. */
export type FolioBlockGuardedDocumentOperationBatch = Omit<
  FolioDocumentOperationBatch,
  "operations"
> & { readonly operations: readonly FolioGuardedDocumentOperation[] };

/**
 * A batch input whose every guarded operation names the block content it read:
 * what an apply without a `snapshot` takes.
 */
export type FolioBlockGuardedDocumentOperationBatchInput = Omit<
  FolioDocumentOperationBatchInput,
  "operations"
> & {
  readonly operations: readonly (
    FolioGuardedDocumentOperation | FolioMarkdownTableInput
  )[];
};

/**
 * What proves the read a batch was built on. `document`: a whole-document
 * version the applying surface compares with the live one right before it
 * applies, so any change since the read refuses the batch. `blocks`: the
 * content hash each guarded operation carries for its block.
 */
export type FolioDocumentOperationReadProof =
  | { readonly read: "document"; readonly version: string }
  | { readonly read: "blocks" };

/** A parsed batch with the read proof it was checked against. */
export type FolioGuardedDocumentOperationBatch =
  | {
      readonly read: "document";
      readonly version: string;
      readonly batch: FolioDocumentOperationBatch;
    }
  | {
      readonly read: "blocks";
      readonly batch: FolioBlockGuardedDocumentOperationBatch;
    };

const isGuardedBlockOperationType = (
  type: FolioDocumentOperationType,
): type is FolioGuardedBlockOperationType =>
  FOLIO_GUARDED_BLOCK_OPERATION_TYPES.some((guarded) => guarded === type);

const holdsBlockGuard = (
  operation: FolioDocumentOperation,
): operation is FolioGuardedDocumentOperation =>
  !isGuardedBlockOperationType(operation.type) ||
  operation.precondition !== undefined;

const holdsBlockGuards = (
  batch: FolioDocumentOperationBatch,
): batch is FolioBlockGuardedDocumentOperationBatch =>
  batch.operations.every(holdsBlockGuard);

const isParsedFolioDocumentOperationBatch = (
  value: unknown,
): value is FolioDocumentOperationBatch =>
  typeof value === "object" &&
  value !== null &&
  parsedFolioDocumentOperationBatches.has(value);

const freezeParsedValue = (value: unknown): void => {
  if (Array.isArray(value)) {
    for (const entry of value) {
      freezeParsedValue(entry);
    }
    Object.freeze(value);
    return;
  }
  if (!isPlainObject(value)) {
    return;
  }
  for (const entry of Object.values(value)) {
    freezeParsedValue(entry);
  }
  Object.freeze(value);
};

const invalidBatch = (path: string, reason: string): never => {
  throw new InvalidFolioDocumentOperationBatchError({
    message: `Invalid document operation batch at ${path}: ${reason}.`,
    path,
    reason,
  });
};

const assertAllowedKeys = (
  value: Record<string, unknown>,
  path: string,
  allowedKeys: readonly string[],
): void => {
  const unexpected = findUnexpectedKey(value, allowedKeys);
  if (unexpected !== undefined) {
    invalidBatch(`${path}.${unexpected}`, "unexpected property");
  }
};

/**
 * Every string in a batch passes through here, so this is where a value an
 * agent sent stops being able to corrupt the package it lands in: XML 1.0
 * admits none of the C0 controls but tab, LF and CR, and no escape can carry
 * one into a document. The batch is otherwise held to exactly what it says, so
 * the rule is the narrowest one that keeps the request usable — drop what
 * cannot be written, map an unpaired surrogate to U+FFFD — rather than
 * rejecting a whole edit over a stray control character. The parsed batch is
 * both what folio applies and what the receipt reports, so the two agree.
 */
const readString = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): string => {
  const candidate = value[key];
  if (typeof candidate === "string") {
    return sanitizeXmlCharacters(candidate);
  }
  return invalidBatch(`${path}.${key}`, "expected a string");
};

const readOptionalString = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): string | undefined => {
  const candidate = value[key];
  if (candidate === undefined) {
    return undefined;
  }
  if (typeof candidate === "string") {
    return sanitizeXmlCharacters(candidate);
  }
  return invalidBatch(`${path}.${key}`, "expected a string when provided");
};

const readOptionalBoolean = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): boolean | undefined => {
  const candidate = value[key];
  if (candidate === undefined) {
    return undefined;
  }
  if (typeof candidate === "boolean") {
    return candidate;
  }
  return invalidBatch(`${path}.${key}`, "expected a boolean when provided");
};

const readClearableBoolean = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): boolean | null | undefined => {
  const candidate = value[key];
  if (candidate === undefined || candidate === null) {
    return candidate;
  }
  if (typeof candidate === "boolean") {
    return candidate;
  }
  return invalidBatch(
    `${path}.${key}`,
    "expected a boolean or null when provided",
  );
};

const readClearableNonEmptyString = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): string | null | undefined => {
  const candidate = value[key];
  if (candidate === undefined || candidate === null) {
    return candidate;
  }
  if (typeof candidate === "string" && candidate.trim().length > 0) {
    return candidate.trim();
  }
  return invalidBatch(
    `${path}.${key}`,
    "expected a non-empty string or null when provided",
  );
};

const readClearableFontSize = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): number | null | undefined => {
  const candidate = value[key];
  if (candidate === undefined || candidate === null) {
    return candidate;
  }
  if (
    typeof candidate === "number" &&
    candidate > 0 &&
    Number.isInteger(candidate * 2)
  ) {
    return candidate;
  }
  return invalidBatch(
    `${path}.${key}`,
    "expected a positive half-point value or null",
  );
};

const readClearableRgbColor = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): string | null | undefined => {
  const candidate = value[key];
  if (candidate === undefined || candidate === null) {
    return candidate;
  }
  if (typeof candidate === "string" && /^#?[0-9a-fA-F]{6}$/u.test(candidate)) {
    return candidate.replace(/^#/u, "").toUpperCase();
  }
  return invalidBatch(
    `${path}.${key}`,
    "expected a six-digit RGB color or null",
  );
};

const readOptionalStringArray = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): string[] | undefined => {
  const candidate = value[key];
  if (candidate === undefined) {
    return undefined;
  }
  if (!Array.isArray(candidate)) {
    return invalidBatch(`${path}.${key}`, "expected an array when provided");
  }
  return candidate.map((item, index) => {
    if (typeof item === "string") {
      return sanitizeXmlCharacters(item);
    }
    return invalidBatch(`${path}.${key}[${index}]`, "expected a string");
  });
};

const readNonNegativeInteger = (
  value: Record<string, unknown>,
  key: string,
  path: string,
): number => {
  const candidate = value[key];
  if (
    typeof candidate === "number" &&
    Number.isSafeInteger(candidate) &&
    candidate >= 0
  ) {
    return candidate;
  }
  return invalidBatch(`${path}.${key}`, "expected a non-negative safe integer");
};

type ReadClearableParagraphAlignmentParams = {
  value: Record<string, unknown>;
  key: string;
  path: string;
};

const readClearableParagraphAlignment = ({
  value,
  key,
  path,
}: ReadClearableParagraphAlignmentParams):
  ParagraphAlignment | null | undefined => {
  const candidate = value[key];
  if (candidate === undefined || candidate === null) {
    return candidate;
  }
  for (const alignment of FOLIO_PARAGRAPH_ALIGNMENT_VALUES) {
    if (candidate === alignment) {
      return alignment;
    }
  }
  return invalidBatch(
    `${path}.${key}`,
    `expected one of ${FOLIO_PARAGRAPH_ALIGNMENT_VALUES.join(", ")} or null when provided`,
  );
};

const PARAGRAPH_SPACING_KEYS = [
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "lineSpacingRule",
  "beforeAutospacing",
  "afterAutospacing",
] as const satisfies readonly (keyof FolioAIParagraphSpacing)[];

const isLineSpacingRule = (value: unknown): value is LineSpacingRule =>
  FOLIO_LINE_SPACING_RULE_VALUES.some((rule) => value === rule);

type ReadClearableParagraphSpacingParams = {
  value: Record<string, unknown>;
  key: string;
  path: string;
};

/**
 * Read one complete direct `w:spacing` cluster. Individual fields are
 * optional so explicit zero and false survive; null removes the child.
 */
const readClearableParagraphSpacing = ({
  value,
  key,
  path,
}: ReadClearableParagraphSpacingParams):
  FolioAIParagraphSpacing | null | undefined => {
  const candidate = value[key];
  if (candidate === undefined || candidate === null) {
    return candidate;
  }
  const spacingPath = `${path}.${key}`;
  if (!isPlainObject(candidate)) {
    return invalidBatch(
      spacingPath,
      "expected an object or null when provided",
    );
  }
  assertAllowedKeys(candidate, spacingPath, PARAGRAPH_SPACING_KEYS);
  if (Object.keys(candidate).length === 0) {
    return invalidBatch(spacingPath, "expected at least one spacing property");
  }

  const spacing: FolioAIParagraphSpacing = {};
  for (const unsignedKey of ["spaceBefore", "spaceAfter"] as const) {
    if (candidate[unsignedKey] !== undefined) {
      spacing[unsignedKey] = readNonNegativeInteger(
        candidate,
        unsignedKey,
        spacingPath,
      );
    }
  }
  const lineSpacing = candidate["lineSpacing"];
  if (lineSpacing !== undefined) {
    if (typeof lineSpacing !== "number" || !Number.isSafeInteger(lineSpacing)) {
      return invalidBatch(
        `${spacingPath}.lineSpacing`,
        "expected a safe signed integer when provided",
      );
    }
    spacing.lineSpacing = lineSpacing;
  }
  const lineSpacingRule = candidate["lineSpacingRule"];
  if (lineSpacingRule !== undefined) {
    if (!isLineSpacingRule(lineSpacingRule)) {
      return invalidBatch(
        `${spacingPath}.lineSpacingRule`,
        `expected one of ${FOLIO_LINE_SPACING_RULE_VALUES.join(", ")} when provided`,
      );
    }
    spacing.lineSpacingRule = lineSpacingRule;
  }
  for (const booleanKey of ["beforeAutospacing", "afterAutospacing"] as const) {
    const booleanValue = candidate[booleanKey];
    if (booleanValue === undefined) {
      continue;
    }
    if (typeof booleanValue !== "boolean") {
      return invalidBatch(
        `${spacingPath}.${booleanKey}`,
        "expected a boolean when provided",
      );
    }
    spacing[booleanKey] = booleanValue;
  }
  return spacing;
};

const PARAGRAPH_INDENTATION_KEYS = [
  "indentLeft",
  "indentRight",
  "indentFirstLine",
  "hangingIndent",
] as const satisfies readonly (keyof FolioAIParagraphIndentation)[];

type ReadClearableParagraphIndentationParams = {
  value: Record<string, unknown>;
  key: string;
  path: string;
};

/** Read one complete direct `w:ind` cluster, preserving zero and false. */
const readClearableParagraphIndentation = ({
  value,
  key,
  path,
}: ReadClearableParagraphIndentationParams):
  FolioAIParagraphIndentation | null | undefined => {
  const candidate = value[key];
  if (candidate === undefined || candidate === null) {
    return candidate;
  }
  const indentationPath = `${path}.${key}`;
  if (!isPlainObject(candidate)) {
    return invalidBatch(
      indentationPath,
      "expected an object or null when provided",
    );
  }
  assertAllowedKeys(candidate, indentationPath, PARAGRAPH_INDENTATION_KEYS);
  if (Object.keys(candidate).length === 0) {
    return invalidBatch(
      indentationPath,
      "expected at least one indentation property",
    );
  }
  const indentation: FolioAIParagraphIndentation = {};
  for (const numberKey of [
    "indentLeft",
    "indentRight",
    "indentFirstLine",
  ] as const) {
    const number = candidate[numberKey];
    if (number === undefined) {
      continue;
    }
    if (typeof number !== "number" || !Number.isSafeInteger(number)) {
      return invalidBatch(
        `${indentationPath}.${numberKey}`,
        "expected a safe integer when provided",
      );
    }
    indentation[numberKey] = number;
  }
  const hangingIndent = candidate["hangingIndent"];
  if (hangingIndent !== undefined) {
    if (typeof hangingIndent !== "boolean") {
      return invalidBatch(
        `${indentationPath}.hangingIndent`,
        "expected a boolean when provided",
      );
    }
    indentation.hangingIndent = hangingIndent;
  }
  return indentation;
};

/** `w:ilvl` names one of an abstract numbering's nine levels. */
const MAX_NEW_LIST_LEVEL = 8;

const LIST_KIND_SET: ReadonlySet<string> = new Set(LIST_KINDS);

const isListKind = (value: string): value is ListKind =>
  LIST_KIND_SET.has(value);

/** OOXML numbering formats accepted when defining a list. */
export const FOLIO_LIST_NUMBER_FORMAT_VALUES: readonly NonNullable<
  FolioAINewListReference["numFmt"]
>[] = Object.freeze(NUMBER_FORMATS.filter((format) => format !== "custom"));

/** A list the operation starts. */
const readNewListReference = (
  candidate: Record<string, unknown>,
  numberingPath: string,
): FolioAINewListReference => {
  assertAllowedKeys(candidate, numberingPath, [
    "kind",
    "format",
    "level",
    "numFmt",
    "lvlText",
    "start",
  ]);
  const format = candidate["format"];
  if (typeof format !== "string" || !isListKind(format)) {
    return invalidBatch(
      `${numberingPath}.format`,
      `expected one of ${LIST_KINDS.join(", ")}`,
    );
  }
  const level =
    candidate["level"] === undefined
      ? undefined
      : readNonNegativeInteger(candidate, "level", numberingPath);
  if (level !== undefined && level > MAX_NEW_LIST_LEVEL) {
    return invalidBatch(
      `${numberingPath}.level`,
      `expected at most ${MAX_NEW_LIST_LEVEL}`,
    );
  }
  const requestedNumFmt = candidate["numFmt"];
  const numFmt = FOLIO_LIST_NUMBER_FORMAT_VALUES.find(
    (value) => value === requestedNumFmt,
  );
  if (requestedNumFmt !== undefined && numFmt === undefined) {
    return invalidBatch(
      `${numberingPath}.numFmt`,
      "expected a supported OOXML numbering format",
    );
  }
  const lvlText = readOptionalString(candidate, "lvlText", numberingPath);
  const start =
    candidate["start"] === undefined
      ? undefined
      : readNonNegativeInteger(candidate, "start", numberingPath);
  return {
    kind: "newList",
    format,
    ...(level === undefined ? {} : { level }),
    ...(numFmt === undefined ? {} : { numFmt }),
    ...(lvlText === undefined ? {} : { lvlText }),
    ...(start === undefined ? {} : { start }),
  };
};

const readClearableNumbering = ({
  value,
  key,
  path,
}: ReadClearableParagraphIndentationParams):
  FolioAIListNumbering | undefined => {
  const candidate = value[key];
  if (candidate === undefined) return undefined;
  const numberingPath = `${path}.${key}`;
  if (!isPlainObject(candidate))
    return invalidBatch(numberingPath, "expected a numbering object");
  const kind = candidate["kind"];
  if (kind === "none" || kind === "inherit") {
    assertAllowedKeys(candidate, numberingPath, ["kind"]);
    return { kind };
  }
  if (kind === "levelOnly") {
    assertAllowedKeys(candidate, numberingPath, ["kind", "ilvl"]);
    const ilvl = readNonNegativeInteger(candidate, "ilvl", numberingPath);
    if (ilvl > MAX_NEW_LIST_LEVEL) {
      return invalidBatch(
        `${numberingPath}.ilvl`,
        `expected at most ${MAX_NEW_LIST_LEVEL}`,
      );
    }
    return { kind, ilvl };
  }
  if (kind === "reference") {
    assertAllowedKeys(candidate, numberingPath, ["kind", "numId", "ilvl"]);
    const numId = readNonNegativeInteger(candidate, "numId", numberingPath);
    if (!isNumberingReference(numId)) {
      return invalidBatch(
        `${numberingPath}.numId`,
        "expected a positive integer",
      );
    }
    if (candidate["ilvl"] === undefined)
      return paragraphNumberingReference({ numId });
    const ilvl = readNonNegativeInteger(candidate, "ilvl", numberingPath);
    if (ilvl > MAX_NEW_LIST_LEVEL) {
      return invalidBatch(
        `${numberingPath}.ilvl`,
        `expected at most ${MAX_NEW_LIST_LEVEL}`,
      );
    }
    return paragraphNumberingReference({ numId, ilvl });
  }
  if (kind === "newList") {
    return readNewListReference(candidate, numberingPath);
  }
  return invalidBatch(
    `${numberingPath}.kind`,
    'expected "none", "inherit", "levelOnly", "reference", or "newList"',
  );
};

/**
 * A rectangular grid of cell texts. Rectangular because a table whose rows
 * hold different cell counts is not a table any consumer can lay out, and the
 * batch is the last place to catch that.
 */
const readTableRows = (
  value: Record<string, unknown>,
  path: string,
): readonly (readonly string[])[] => {
  const rows = value["rows"];
  const rowsPath = `${path}.rows`;
  if (!Array.isArray(rows) || rows.length === 0) {
    return invalidBatch(rowsPath, "expected a non-empty array");
  }
  const parsed = rows.map((row, index) => {
    if (!Array.isArray(row) || row.length === 0) {
      return invalidBatch(
        `${rowsPath}[${String(index)}]`,
        "expected a non-empty array",
      );
    }
    return row.map((cell, cellIndex) => {
      if (typeof cell !== "string") {
        return invalidBatch(
          `${rowsPath}[${String(index)}][${String(cellIndex)}]`,
          "expected a string",
        );
      }
      return cell;
    });
  });
  const width = parsed[0]?.length ?? 0;
  if (parsed.some((row) => row.length !== width)) {
    return invalidBatch(
      rowsPath,
      "expected every row to hold the same number of cells",
    );
  }
  return parsed;
};

type ReadParagraphPropertiesOptions = {
  value: Record<string, unknown>;
  key:
    | "properties"
    | "firstParagraphProperties"
    | "secondParagraphProperties"
    | "mergedParagraphProperties";
  path: string;
};

const readClearableOutlineLevel = (
  value: Record<string, unknown>,
  path: string,
): OutlineLevel | null | undefined => {
  const candidate = value["outlineLevel"];
  if (candidate === undefined || candidate === null) return candidate;
  if (!isPlainObject(candidate)) {
    return invalidBatch(`${path}.outlineLevel`, "expected an outline level");
  }
  assertAllowedKeys(candidate, `${path}.outlineLevel`, ["kind", "level"]);
  const outlineLevel = outlineLevelFromAttrValue(candidate);
  if (outlineLevel === null) {
    return invalidBatch(
      `${path}.outlineLevel`,
      "expected a valid outline level",
    );
  }
  return outlineLevel;
};

const readParagraphProperties = ({
  value,
  key,
  path,
}: ReadParagraphPropertiesOptions): FolioAIBlockParagraphProperties => {
  const candidate = value[key];
  const propertiesPath = `${path}.${key}`;
  if (!isPlainObject(candidate)) {
    return invalidBatch(propertiesPath, "expected an object");
  }
  assertAllowedKeys(candidate, propertiesPath, [
    "styleId",
    "outlineLevel",
    "numbering",
    "alignment",
    "spacing",
    "indentation",
  ]);
  const rawStyleId = candidate["styleId"];
  const styleId =
    rawStyleId === null
      ? null
      : readOptionalString(candidate, "styleId", propertiesPath);
  const outlineLevel = readClearableOutlineLevel(candidate, propertiesPath);
  const numbering = readClearableNumbering({
    value: candidate,
    key: "numbering",
    path: propertiesPath,
  });
  const alignment = readClearableParagraphAlignment({
    value: candidate,
    key: "alignment",
    path: propertiesPath,
  });
  const spacing = readClearableParagraphSpacing({
    value: candidate,
    key: "spacing",
    path: propertiesPath,
  });
  const indentation = readClearableParagraphIndentation({
    value: candidate,
    key: "indentation",
    path: propertiesPath,
  });
  if (
    styleId === undefined &&
    outlineLevel === undefined &&
    numbering === undefined &&
    alignment === undefined &&
    spacing === undefined &&
    indentation === undefined
  ) {
    return invalidBatch(
      propertiesPath,
      "expected at least one property to set",
    );
  }
  return {
    ...(styleId !== undefined && { styleId }),
    ...(outlineLevel !== undefined && { outlineLevel }),
    ...(numbering !== undefined && { numbering }),
    ...(alignment !== undefined && { alignment }),
    ...(spacing !== undefined && { spacing }),
    ...(indentation !== undefined && { indentation }),
  };
};

const readTextRange = (
  value: Record<string, unknown>,
  path: string,
): FolioAITextRangeHandle => {
  const candidate = value["range"];
  const rangePath = `${path}.range`;
  if (!isPlainObject(candidate)) {
    return invalidBatch(rangePath, "expected an object");
  }
  assertAllowedKeys(candidate, rangePath, [
    "type",
    "story",
    "blockId",
    "startOffset",
    "endOffset",
    "selectedTextHash",
  ]);
  if (candidate["type"] !== "textRange") {
    return invalidBatch(`${rangePath}.type`, 'expected "textRange"');
  }
  if (candidate["story"] !== "main") {
    return invalidBatch(`${rangePath}.story`, 'expected "main"');
  }
  const blockId = canonicalHexId(readString(candidate, "blockId", rangePath));
  if (blockId.length === 0) {
    return invalidBatch(`${rangePath}.blockId`, "expected a non-empty string");
  }
  const startOffset = readNonNegativeInteger(
    candidate,
    "startOffset",
    rangePath,
  );
  const endOffset = readNonNegativeInteger(candidate, "endOffset", rangePath);
  if (endOffset <= startOffset) {
    return invalidBatch(
      `${rangePath}.endOffset`,
      "expected a value greater than startOffset",
    );
  }
  const selectedTextHash = readString(candidate, "selectedTextHash", rangePath);
  if (!/^h[0-9a-z]+$/.test(selectedTextHash)) {
    return invalidBatch(
      `${rangePath}.selectedTextHash`,
      "expected a normalized text hash",
    );
  }
  return {
    type: "textRange",
    story: "main",
    blockId,
    startOffset,
    endOffset,
    selectedTextHash,
  };
};

const readInlineFormatting = (
  value: Record<string, unknown>,
  path: string,
): FolioAIInlineFormattingPatch => {
  const candidate = value["formatting"];
  const formattingPath = `${path}.formatting`;
  if (!isPlainObject(candidate)) {
    return invalidBatch(formattingPath, "expected an object");
  }
  assertAllowedKeys(candidate, formattingPath, [
    "bold",
    "italic",
    "underline",
    "strike",
    "fontFamily",
    "fontSizePt",
    "color",
    "highlight",
  ]);
  const bold = readClearableBoolean(candidate, "bold", formattingPath);
  const italic = readClearableBoolean(candidate, "italic", formattingPath);
  const underline = readClearableBoolean(
    candidate,
    "underline",
    formattingPath,
  );
  const strike = readClearableBoolean(candidate, "strike", formattingPath);
  const fontFamily = readClearableNonEmptyString(
    candidate,
    "fontFamily",
    formattingPath,
  );
  const fontSizePt = readClearableFontSize(
    candidate,
    "fontSizePt",
    formattingPath,
  );
  const color = readClearableRgbColor(candidate, "color", formattingPath);
  const requestedHighlight = candidate["highlight"];
  const highlight =
    requestedHighlight == null
      ? requestedHighlight
      : FOLIO_HIGHLIGHT_COLOR_VALUES.find(
          (namedColor) => namedColor === requestedHighlight,
        );
  if (requestedHighlight !== undefined && highlight === undefined) {
    return invalidBatch(
      `${formattingPath}.highlight`,
      "expected a named OOXML highlight color or null",
    );
  }
  if (
    bold === undefined &&
    italic === undefined &&
    underline === undefined &&
    strike === undefined &&
    fontFamily === undefined &&
    fontSizePt === undefined &&
    color === undefined &&
    highlight === undefined
  ) {
    return invalidBatch(
      formattingPath,
      "expected at least one formatting property",
    );
  }
  return {
    ...(bold !== undefined && { bold }),
    ...(italic !== undefined && { italic }),
    ...(underline !== undefined && { underline }),
    ...(strike !== undefined && { strike }),
    ...(fontFamily !== undefined && { fontFamily }),
    ...(fontSizePt !== undefined && { fontSizePt }),
    ...(color !== undefined && { color }),
    ...(highlight !== undefined && { highlight }),
  };
};

const readOptionalComment = (
  value: Record<string, unknown>,
  path: string,
): { text: string } | undefined => {
  const candidate = value["comment"];
  if (candidate === undefined) {
    return undefined;
  }
  if (isPlainObject(candidate)) {
    assertAllowedKeys(candidate, `${path}.comment`, ["text"]);
    return { text: readString(candidate, "text", `${path}.comment`) };
  }
  return invalidBatch(`${path}.comment`, "expected an object when provided");
};

const readOptionalPrecondition = (
  value: Record<string, unknown>,
  path: string,
): FolioAIEditPrecondition | undefined => {
  const candidate = value["precondition"];
  if (candidate === undefined) {
    return undefined;
  }
  if (!isPlainObject(candidate)) {
    return invalidBatch(
      `${path}.precondition`,
      "expected an object when provided",
    );
  }
  const preconditionPath = `${path}.precondition`;
  assertAllowedKeys(candidate, preconditionPath, ["blockContentHash"]);
  const blockContentHash = readString(
    candidate,
    "blockContentHash",
    preconditionPath,
  );
  if (!CONTENT_HASH_128_PATTERN.test(blockContentHash)) {
    return invalidBatch(
      `${preconditionPath}.blockContentHash`,
      "expected a block content hash (32 lowercase hexadecimal digits)",
    );
  }
  return { blockContentHash };
};

const isReviewSeverity = (value: unknown): value is FolioAIEditSeverity =>
  value === "low" || value === "medium" || value === "high";

const readReviewMeta = (
  value: Record<string, unknown>,
  path: string,
): FolioAIEditReviewMeta => {
  const severity = value["severity"];
  if (severity !== undefined && !isReviewSeverity(severity)) {
    return invalidBatch(
      `${path}.severity`,
      'expected "low", "medium", or "high" when provided',
    );
  }
  const area = readOptionalString(value, "area", path);
  return {
    ...(severity !== undefined && { severity }),
    ...(area !== undefined && { area }),
  };
};

/** Each operation variant under its discriminator; one pass over the union. */
type OperationsByType = {
  [
    Operation in FolioDocumentOperationBatchInput["operations"][number] as Operation["type"]
  ]: Operation;
};

/**
 * One decision per typed property of each operation: `true` when the wire
 * contract accepts it, `false` when the type carries it but the parser
 * rejects it. Typed against the operation union, so a property added to a
 * type without a decision here fails to compile, and a decision for a
 * property the type lacks is an excess property.
 */
type KeysOfUnion<T> = T extends unknown ? keyof T : never;

type OperationKeyDecisions = {
  [T in FolioDocumentOperationType]: Readonly<
    Record<KeysOfUnion<OperationsByType[T]>, boolean>
  >;
};

const COMMON_OPERATION_KEY_DECISIONS = {
  id: true,
  type: true,
  blockId: true,
  severity: true,
  area: true,
  precondition: true,
  suggestionId: true,
} as const;

const RANGE_OPERATION_KEY_DECISIONS = {
  id: true,
  type: true,
  range: true,
  severity: true,
  area: true,
  precondition: true,
} as const;

const OPERATION_KEY_DECISIONS = {
  replaceInBlock: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    find: true,
    replace: true,
    comment: true,
  },
  replaceRange: {
    ...RANGE_OPERATION_KEY_DECISIONS,
    suggestionId: true,
    replace: true,
    comment: true,
  },
  commentOnRange: {
    ...RANGE_OPERATION_KEY_DECISIONS,
    suggestionId: false,
    comment: true,
  },
  formatRange: {
    ...RANGE_OPERATION_KEY_DECISIONS,
    suggestionId: true,
    formatting: true,
  },
  insertAfterBlock: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    text: true,
    textFormat: true,
    inheritFormatting: true,
    alignment: true,
    spacing: true,
    indentation: true,
    lineBreakMode: true,
    formattingScope: true,
    tablePlacement: true,
    numbering: true,
    moveId: true,
    pageBreakBefore: true,
    hardPageBreak: true,
    styleId: true,
    outlineLevel: true,
    comment: true,
  },
  insertBeforeBlock: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    text: true,
    textFormat: true,
    inheritFormatting: true,
    alignment: true,
    spacing: true,
    indentation: true,
    lineBreakMode: true,
    formattingScope: true,
    tablePlacement: true,
    numbering: true,
    moveId: true,
    pageBreakBefore: true,
    hardPageBreak: true,
    styleId: true,
    outlineLevel: true,
    comment: true,
  },
  replaceBlock: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    text: true,
    preserveFormatting: true,
    styleId: true,
    comment: true,
  },
  deleteBlock: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    moveId: true,
    comment: true,
  },
  splitBlock: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    offset: true,
    separator: true,
    firstParagraphProperties: true,
    secondParagraphProperties: true,
  },
  mergeBlockWithNext: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    separator: true,
    mergedParagraphProperties: true,
  },
  setBlockParagraphProperties: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    properties: true,
  },
  insertTable: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    position: true,
    rows: true,
    text: true,
    textFormat: true,
  },
  deleteTable: COMMON_OPERATION_KEY_DECISIONS,
  commentOnBlock: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    quote: true,
    comment: true,
  },
  insertSignatureTable: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    position: true,
    parties: true,
    comment: true,
  },
  insertTableRow: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    position: true,
    cellTexts: true,
  },
  deleteTableRow: COMMON_OPERATION_KEY_DECISIONS,
  insertTableColumn: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    position: true,
    columnCount: true,
    cellTexts: true,
  },
  deleteTableColumn: COMMON_OPERATION_KEY_DECISIONS,
  mergeTableCells: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    endBlockId: true,
    rowCount: true,
  },
  splitTableCell: COMMON_OPERATION_KEY_DECISIONS,
  deleteNote: {
    ...COMMON_OPERATION_KEY_DECISIONS,
    marker: true,
  },
} as const satisfies OperationKeyDecisions;

const acceptedKeys = (
  decisions: Readonly<Record<string, boolean>>,
): readonly string[] =>
  Object.keys(decisions).filter((key) => decisions[key] === true);

/**
 * Every property each operation type accepts on the wire; the parser
 * rejects any other key. Exported so a lenient front door (an LLM tool
 * decoder) can strip stray keys with the same knowledge instead of
 * guessing, and so tool schemas can be derived from the contract.
 */
export const FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE: Readonly<{
  readonly replaceInBlock: readonly string[];
  readonly replaceRange: readonly string[];
  readonly commentOnRange: readonly string[];
  readonly formatRange: readonly string[];
  readonly insertAfterBlock: readonly string[];
  readonly insertBeforeBlock: readonly string[];
  readonly replaceBlock: readonly string[];
  readonly deleteBlock: readonly string[];
  readonly splitBlock: readonly string[];
  readonly mergeBlockWithNext: readonly string[];
  readonly setBlockParagraphProperties: readonly string[];
  readonly insertTable: readonly string[];
  readonly deleteTable: readonly string[];
  readonly commentOnBlock: readonly string[];
  readonly insertSignatureTable: readonly string[];
  readonly insertTableRow: readonly string[];
  readonly deleteTableRow: readonly string[];
  readonly insertTableColumn: readonly string[];
  readonly deleteTableColumn: readonly string[];
  readonly mergeTableCells: readonly string[];
  readonly splitTableCell: readonly string[];
  readonly deleteNote: readonly string[];
}> = Object.freeze({
  replaceInBlock: acceptedKeys(OPERATION_KEY_DECISIONS.replaceInBlock),
  replaceRange: acceptedKeys(OPERATION_KEY_DECISIONS.replaceRange),
  commentOnRange: acceptedKeys(OPERATION_KEY_DECISIONS.commentOnRange),
  formatRange: acceptedKeys(OPERATION_KEY_DECISIONS.formatRange),
  insertAfterBlock: acceptedKeys(OPERATION_KEY_DECISIONS.insertAfterBlock),
  insertBeforeBlock: acceptedKeys(OPERATION_KEY_DECISIONS.insertBeforeBlock),
  replaceBlock: acceptedKeys(OPERATION_KEY_DECISIONS.replaceBlock),
  deleteBlock: acceptedKeys(OPERATION_KEY_DECISIONS.deleteBlock),
  splitBlock: acceptedKeys(OPERATION_KEY_DECISIONS.splitBlock),
  mergeBlockWithNext: acceptedKeys(OPERATION_KEY_DECISIONS.mergeBlockWithNext),
  setBlockParagraphProperties: acceptedKeys(
    OPERATION_KEY_DECISIONS.setBlockParagraphProperties,
  ),
  insertTable: acceptedKeys(OPERATION_KEY_DECISIONS.insertTable),
  deleteTable: acceptedKeys(OPERATION_KEY_DECISIONS.deleteTable),
  commentOnBlock: acceptedKeys(OPERATION_KEY_DECISIONS.commentOnBlock),
  insertSignatureTable: acceptedKeys(
    OPERATION_KEY_DECISIONS.insertSignatureTable,
  ),
  insertTableRow: acceptedKeys(OPERATION_KEY_DECISIONS.insertTableRow),
  deleteTableRow: acceptedKeys(OPERATION_KEY_DECISIONS.deleteTableRow),
  insertTableColumn: acceptedKeys(OPERATION_KEY_DECISIONS.insertTableColumn),
  deleteTableColumn: acceptedKeys(OPERATION_KEY_DECISIONS.deleteTableColumn),
  mergeTableCells: acceptedKeys(OPERATION_KEY_DECISIONS.mergeTableCells),
  splitTableCell: acceptedKeys(OPERATION_KEY_DECISIONS.splitTableCell),
  deleteNote: acceptedKeys(OPERATION_KEY_DECISIONS.deleteNote),
} as const satisfies Readonly<
  Record<FolioDocumentOperationType, readonly string[]>
>);

const isFolioDocumentOperationType = (
  value: string,
): value is FolioDocumentOperationType =>
  Object.hasOwn(FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE, value);

/**
 * One entry per party, with every person signing for it under
 * `signatories`. A party named twice (by its comparable name) is rejected
 * rather than rendered as two columns that read as two parties.
 */
const parseSignatureParties = (
  value: Record<string, unknown>,
  path: string,
): FolioAISignatureParty[] => {
  const parties = value["parties"];
  if (!Array.isArray(parties)) {
    return invalidBatch(`${path}.parties`, "expected an array");
  }
  const firstIndexByKey = new Map<string, number>();
  return parties.map((party, index) => {
    const partyPath = `${path}.parties[${index}]`;
    if (!isPlainObject(party)) {
      return invalidBatch(partyPath, "expected an object");
    }
    assertAllowedKeys(party, partyPath, ["name", "signatories"]);
    const name = readString(party, "name", partyPath);
    const key = signaturePartyKey(name);
    const firstIndex = firstIndexByKey.get(key);
    if (firstIndex !== undefined) {
      return invalidBatch(
        `${partyPath}.name`,
        `repeats the party at parties[${firstIndex}]; list every signatory of one party in its signatories`,
      );
    }
    firstIndexByKey.set(key, index);
    const signatories = party["signatories"];
    if (!Array.isArray(signatories)) {
      return invalidBatch(`${partyPath}.signatories`, "expected an array");
    }
    return {
      name,
      signatories: signatories.map((signatory, signatoryIndex) => {
        const signatoryPath = `${partyPath}.signatories[${signatoryIndex}]`;
        if (!isPlainObject(signatory)) {
          return invalidBatch(signatoryPath, "expected an object");
        }
        assertAllowedKeys(signatory, signatoryPath, ["name", "title"]);
        const signatoryName = readOptionalString(
          signatory,
          "name",
          signatoryPath,
        );
        const title = readOptionalString(signatory, "title", signatoryPath);
        const parsed: FolioAISignatureParty["signatories"][number] = {};
        if (signatoryName !== undefined) {
          parsed.name = signatoryName;
        }
        if (title !== undefined) {
          parsed.title = title;
        }
        return parsed;
      }),
    };
  });
};

const readOptionalHardPageBreak = (
  value: Record<string, unknown>,
  path: string,
): { clear?: BreakContent["clear"] } | undefined => {
  const candidate = value["hardPageBreak"];
  if (candidate === undefined) {
    return undefined;
  }
  if (!isPlainObject(candidate)) {
    return invalidBatch(
      `${path}.hardPageBreak`,
      "expected an object when provided",
    );
  }
  const hardPageBreakPath = `${path}.hardPageBreak`;
  assertAllowedKeys(candidate, hardPageBreakPath, ["clear"]);
  const clear = candidate["clear"];
  if (clear === undefined) {
    return {};
  }
  const validatedClear = FOLIO_PAGE_BREAK_CLEAR_VALUES.find(
    (supported) => supported === clear,
  );
  if (validatedClear === undefined) {
    return invalidBatch(
      `${hardPageBreakPath}.clear`,
      "expected a supported break clear value",
    );
  }
  return { clear: validatedClear };
};

const parseDocumentOperation = (
  value: unknown,
  index: number,
): FolioDocumentOperation => {
  const path = `$.operations[${index}]`;
  if (!isPlainObject(value)) {
    return invalidBatch(path, "expected an object");
  }

  const id = readString(value, "id", path);
  const type = readString(value, "type", path);
  if (!isFolioDocumentOperationType(type)) {
    return invalidBatch(`${path}.type`, `unsupported operation type "${type}"`);
  }
  assertAllowedKeys(value, path, FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE[type]);
  const reviewMeta = readReviewMeta(value, path);
  const precondition = readOptionalPrecondition(value, path);
  const suggestionId = readOptionalString(value, "suggestionId", path);
  const comment = readOptionalComment(value, path);
  const operationMeta = {
    ...reviewMeta,
    ...(precondition !== undefined && { precondition }),
    ...(suggestionId !== undefined && { suggestionId }),
  };

  if (type === "replaceRange") {
    return {
      ...operationMeta,
      id,
      type,
      range: readTextRange(value, path),
      replace: readString(value, "replace", path),
      ...(comment !== undefined && { comment }),
    };
  }

  if (type === "commentOnRange") {
    if (comment === undefined) {
      return invalidBatch(`${path}.comment`, "expected an object");
    }
    return {
      ...operationMeta,
      id,
      type,
      range: readTextRange(value, path),
      comment,
    };
  }

  if (type === "formatRange") {
    return {
      ...operationMeta,
      id,
      type,
      range: readTextRange(value, path),
      formatting: readInlineFormatting(value, path),
    };
  }

  const blockId = canonicalHexId(readString(value, "blockId", path));

  if (type === "insertTable") {
    const position = value["position"];
    if (
      position !== undefined &&
      position !== "after" &&
      position !== "before"
    ) {
      return invalidBatch(
        `${path}.position`,
        'expected "after" or "before" when provided',
      );
    }
    const textFormat = value["textFormat"];
    let rows: readonly (readonly string[])[];
    if (textFormat === "markdown") {
      if (value["rows"] !== undefined)
        return invalidBatch(
          `${path}.rows`,
          "cannot combine with a Markdown table",
        );
      const text = readString(value, "text", path);
      if (value["text"] !== text)
        return invalidBatch(
          `${path}.text`,
          "Markdown contains invalid XML characters",
        );
      const compiled = compileMarkdownTableRows(text);
      if (compiled.isErr()) return invalidBatch(`${path}.text`, compiled.error);
      rows = compiled.value;
    } else {
      if (textFormat !== undefined)
        return invalidBatch(
          `${path}.textFormat`,
          'expected "markdown" when provided',
        );
      if (value["text"] !== undefined)
        return invalidBatch(`${path}.text`, 'requires textFormat: "markdown"');
      rows = readTableRows(value, path);
    }
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      ...(position !== undefined && { position }),
      rows,
    };
  }

  if (type === "deleteTable") {
    return { ...operationMeta, id, type, blockId };
  }

  if (type === "deleteNote") {
    const marker = readString(value, "marker", path);
    if (!isNoteReferenceMarker(marker)) {
      return invalidBatch(
        `${path}.marker`,
        "expected a note reference marker such as [^1] or [^e1]",
      );
    }
    return { ...operationMeta, id, type, blockId, marker };
  }

  if (type === "setBlockParagraphProperties") {
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      properties: readParagraphProperties({ value, key: "properties", path }),
    };
  }

  if (type === "splitBlock" || type === "mergeBlockWithNext") {
    const separator = readOptionalString(value, "separator", path);
    if (type === "mergeBlockWithNext") {
      const mergedParagraphProperties =
        value["mergedParagraphProperties"] === undefined
          ? undefined
          : readParagraphProperties({
              value,
              key: "mergedParagraphProperties",
              path,
            });
      return {
        ...operationMeta,
        id,
        type,
        blockId,
        ...(separator !== undefined && { separator }),
        ...(mergedParagraphProperties !== undefined && {
          mergedParagraphProperties,
        }),
      };
    }
    const firstParagraphProperties =
      value["firstParagraphProperties"] === undefined
        ? undefined
        : readParagraphProperties({
            value,
            key: "firstParagraphProperties",
            path,
          });
    const secondParagraphProperties =
      value["secondParagraphProperties"] === undefined
        ? undefined
        : readParagraphProperties({
            value,
            key: "secondParagraphProperties",
            path,
          });
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      offset: readNonNegativeInteger(value, "offset", path),
      ...(separator !== undefined && { separator }),
      ...(firstParagraphProperties !== undefined && {
        firstParagraphProperties,
      }),
      ...(secondParagraphProperties !== undefined && {
        secondParagraphProperties,
      }),
    };
  }

  if (type === "replaceInBlock") {
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      find: readString(value, "find", path),
      replace: readString(value, "replace", path),
      ...(comment !== undefined && { comment }),
    };
  }

  if (type === "insertAfterBlock" || type === "insertBeforeBlock") {
    const inheritFormatting = readOptionalBoolean(
      value,
      "inheritFormatting",
      path,
    );
    const pageBreakBefore = readOptionalBoolean(value, "pageBreakBefore", path);
    const hardPageBreak = readOptionalHardPageBreak(value, path);
    const styleId =
      value["styleId"] === null
        ? null
        : readOptionalString(value, "styleId", path);
    const outlineLevel = readClearableOutlineLevel(value, path);
    const moveId = readOptionalString(value, "moveId", path);
    const numbering = readClearableNumbering({ value, key: "numbering", path });
    const alignment = readClearableParagraphAlignment({
      value,
      key: "alignment",
      path,
    });
    const spacing = readClearableParagraphSpacing({
      value,
      key: "spacing",
      path,
    });
    const indentation = readClearableParagraphIndentation({
      value,
      key: "indentation",
      path,
    });
    const lineBreakMode = value["lineBreakMode"];
    if (
      lineBreakMode !== undefined &&
      lineBreakMode !== "paragraph" &&
      lineBreakMode !== "inline"
    ) {
      return invalidBatch(
        `${path}.lineBreakMode`,
        'expected "paragraph" or "inline" when provided',
      );
    }
    const formattingScope = value["formattingScope"];
    if (
      formattingScope !== undefined &&
      formattingScope !== "firstParagraph" &&
      formattingScope !== "allParagraphs"
    ) {
      return invalidBatch(
        `${path}.formattingScope`,
        'expected "firstParagraph" or "allParagraphs" when provided',
      );
    }
    const tablePlacement = value["tablePlacement"];
    if (
      tablePlacement !== undefined &&
      tablePlacement !== "inCell" &&
      tablePlacement !== "besideTable"
    ) {
      return invalidBatch(
        `${path}.tablePlacement`,
        'expected "inCell" or "besideTable" when provided',
      );
    }
    const text = readString(value, "text", path);
    const textFormat = value["textFormat"];
    if (textFormat !== undefined && textFormat !== "markdown")
      return invalidBatch(
        `${path}.textFormat`,
        'expected "markdown" when provided',
      );
    if (textFormat === "markdown") {
      if (value["text"] !== text)
        return invalidBatch(
          `${path}.text`,
          "Markdown contains invalid XML characters",
        );
      for (const key of [
        "inheritFormatting",
        "alignment",
        "spacing",
        "indentation",
        "lineBreakMode",
        "formattingScope",
        "numbering",
        "moveId",
        "pageBreakBefore",
        "hardPageBreak",
        "styleId",
        "outlineLevel",
        "comment",
      ]) {
        if (value[key] !== undefined)
          return invalidBatch(
            `${path}.${key}`,
            "cannot combine with Markdown insertion",
          );
      }
    }
    if (hardPageBreak !== undefined && text.length > 0) {
      return invalidBatch(
        `${path}.text`,
        'omit hardPageBreak to insert text, or set text to "" to insert a hard page break',
      );
    }
    if (hardPageBreak !== undefined && pageBreakBefore !== undefined) {
      return invalidBatch(
        `${path}.pageBreakBefore`,
        "cannot combine hardPageBreak with pageBreakBefore",
      );
    }
    if (hardPageBreak !== undefined && lineBreakMode !== undefined) {
      return invalidBatch(
        `${path}.lineBreakMode`,
        "cannot combine hardPageBreak with lineBreakMode",
      );
    }
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      text,
      ...(textFormat !== undefined && { textFormat }),
      ...(inheritFormatting !== undefined && { inheritFormatting }),
      ...(alignment !== undefined && { alignment }),
      ...(spacing !== undefined && { spacing }),
      ...(indentation !== undefined && { indentation }),
      ...(lineBreakMode !== undefined && { lineBreakMode }),
      ...(formattingScope !== undefined && { formattingScope }),
      ...(tablePlacement !== undefined && { tablePlacement }),
      ...(numbering !== undefined && { numbering }),
      ...(moveId !== undefined && { moveId }),
      ...(pageBreakBefore !== undefined && { pageBreakBefore }),
      ...(hardPageBreak !== undefined && { hardPageBreak }),
      ...(styleId !== undefined && { styleId }),
      ...(outlineLevel !== undefined && { outlineLevel }),
      ...(comment !== undefined && { comment }),
    };
  }

  if (type === "replaceBlock") {
    const preserveFormatting = readOptionalBoolean(
      value,
      "preserveFormatting",
      path,
    );
    const styleId =
      value["styleId"] === null
        ? null
        : readOptionalString(value, "styleId", path);
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      text: readString(value, "text", path),
      ...(preserveFormatting !== undefined && { preserveFormatting }),
      ...(styleId !== undefined && { styleId }),
      ...(comment !== undefined && { comment }),
    };
  }

  if (type === "deleteBlock") {
    const moveId = readOptionalString(value, "moveId", path);
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      ...(moveId !== undefined && { moveId }),
      ...(comment !== undefined && { comment }),
    };
  }

  if (type === "commentOnBlock") {
    if (comment === undefined) {
      return invalidBatch(`${path}.comment`, "expected an object");
    }
    const quote = readOptionalString(value, "quote", path);
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      ...(quote !== undefined && { quote }),
      comment,
    };
  }

  if (type === "insertSignatureTable") {
    const position = value["position"];
    if (
      position !== undefined &&
      position !== "after" &&
      position !== "before"
    ) {
      return invalidBatch(
        `${path}.position`,
        'expected "after" or "before" when provided',
      );
    }
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      ...(position !== undefined && { position }),
      parties: parseSignatureParties(value, path),
      ...(comment !== undefined && { comment }),
    };
  }

  if (type === "insertTableRow") {
    const position = value["position"];
    if (
      position !== undefined &&
      position !== "after" &&
      position !== "before"
    ) {
      return invalidBatch(
        `${path}.position`,
        'expected "after" or "before" when provided',
      );
    }
    const cellTexts = readOptionalStringArray(value, "cellTexts", path);
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      ...(position !== undefined && { position }),
      ...(cellTexts !== undefined && { cellTexts }),
    };
  }

  if (type === "deleteTableRow") {
    return { ...operationMeta, id, type, blockId };
  }

  if (type === "insertTableColumn") {
    const position = value["position"];
    if (
      position !== undefined &&
      position !== "after" &&
      position !== "before"
    ) {
      return invalidBatch(
        `${path}.position`,
        'expected "after" or "before" when provided',
      );
    }
    const columnCount =
      value["columnCount"] === undefined
        ? undefined
        : readNonNegativeInteger(value, "columnCount", path);
    if (
      columnCount !== undefined &&
      (columnCount < 1 || columnCount > FOLIO_MAX_TABLE_COLUMN_COUNT)
    ) {
      return invalidBatch(
        `${path}.columnCount`,
        `expected an integer from 1 to ${FOLIO_MAX_TABLE_COLUMN_COUNT}`,
      );
    }
    const cellTexts = readOptionalStringArray(value, "cellTexts", path);
    return {
      ...operationMeta,
      id,
      type,
      blockId,
      ...(position !== undefined && { position }),
      ...(columnCount !== undefined && { columnCount }),
      ...(cellTexts !== undefined && { cellTexts }),
    };
  }

  if (type === "deleteTableColumn") {
    return { ...operationMeta, id, type, blockId };
  }

  if (type === "mergeTableCells") {
    const endBlockId = readOptionalString(value, "endBlockId", path);
    const rawRowCount = value["rowCount"];
    if ((endBlockId === undefined) === (rawRowCount === undefined)) {
      return invalidBatch(
        path,
        "expected exactly one of endBlockId or rowCount",
      );
    }
    if (endBlockId !== undefined) {
      if (endBlockId.length === 0) {
        return invalidBatch(
          `${path}.endBlockId`,
          "expected a non-empty string",
        );
      }
      return {
        ...operationMeta,
        id,
        type,
        blockId,
        endBlockId: canonicalHexId(endBlockId),
      };
    }
    const rowCount = readNonNegativeInteger(value, "rowCount", path);
    if (rowCount < 2) {
      return invalidBatch(
        `${path}.rowCount`,
        "expected an integer greater than or equal to 2",
      );
    }
    return { ...operationMeta, id, type, blockId, rowCount };
  }

  // splitTableCell: the type guard above admits nothing else.
  return { ...operationMeta, id, type, blockId };
};

const readOptionalBatchPrecondition = (
  value: Record<string, unknown>,
): FolioDocumentOperationBatchPrecondition | undefined => {
  const candidate = value["precondition"];
  if (candidate === undefined) {
    return undefined;
  }
  if (!isPlainObject(candidate)) {
    return invalidBatch("$.precondition", "expected an object when provided");
  }
  assertAllowedKeys(
    candidate,
    "$.precondition",
    FOLIO_DOCUMENT_OPERATION_BATCH_PRECONDITIONS,
  );
  const documentVersion = readString(
    candidate,
    "documentVersion",
    "$.precondition",
  );
  if (documentVersion.length === 0) {
    return invalidBatch(
      "$.precondition.documentVersion",
      "expected a non-empty string",
    );
  }
  return { documentVersion };
};

export const parseFolioDocumentOperationBatch = (
  value: unknown,
): FolioDocumentOperationBatch => {
  if (isParsedFolioDocumentOperationBatch(value)) {
    return value;
  }
  if (!isPlainObject(value)) {
    return invalidBatch("$", "expected an object");
  }
  assertAllowedKeys(value, "$", [
    "version",
    "operations",
    "mode",
    "atomic",
    "dryRun",
    "precondition",
    "existingRevisions",
  ]);
  const version = assertSupportedFolioDocumentOperationVersion(
    value["version"],
  );
  const operations = value["operations"];
  if (!Array.isArray(operations)) {
    return invalidBatch("$.operations", "expected an array");
  }
  const mode = value["mode"];
  if (
    mode !== undefined &&
    mode !== "direct" &&
    mode !== "tracked-changes" &&
    mode !== "suggested"
  ) {
    return invalidBatch(
      "$.mode",
      'expected "direct", "tracked-changes", or "suggested" when provided',
    );
  }
  const atomic = readOptionalBoolean(value, "atomic", "$");
  const dryRun = readOptionalBoolean(value, "dryRun", "$");
  const precondition = readOptionalBatchPrecondition(value);
  const requestedPolicy = value["existingRevisions"];
  const existingRevisions = FOLIO_EXISTING_REVISION_POLICIES.find(
    (policy) => policy === requestedPolicy,
  );
  if (requestedPolicy !== undefined && existingRevisions === undefined) {
    return invalidBatch(
      "$.existingRevisions",
      'expected "allow" or "refuse-cross-author" when provided',
    );
  }
  const parsedOperations = operations.map(parseDocumentOperation);
  const operationIds = new Set<string>();
  for (const [index, operation] of parsedOperations.entries()) {
    if (operationIds.has(operation.id)) {
      return invalidBatch(
        `$.operations[${index}].id`,
        "expected a unique operation id",
      );
    }
    operationIds.add(operation.id);
  }
  const parsedBatch = {
    version,
    operations: parsedOperations,
    ...(mode !== undefined && { mode }),
    ...(atomic !== undefined && { atomic }),
    ...(dryRun !== undefined && { dryRun }),
    ...(precondition !== undefined && { precondition }),
    ...(existingRevisions !== undefined && { existingRevisions }),
  } satisfies FolioDocumentOperationBatch;
  freezeParsedValue(parsedBatch);
  parsedFolioDocumentOperationBatches.add(parsedBatch);
  return parsedBatch;
};

const unguardedOperation = (batch: FolioDocumentOperationBatch): never => {
  for (const [index, operation] of batch.operations.entries()) {
    if (!holdsBlockGuard(operation))
      return invalidBatch(
        `$.operations[${index}].precondition`,
        `required on ${operation.type}: pass the blockContentHash the block had when you read it`,
      );
  }
  return panic(
    "A batch that fails the block guard has an unguarded operation.",
  );
};

/**
 * {@link parseFolioDocumentOperationBatch} under a `blocks` read: every
 * operation in {@link FOLIO_GUARDED_BLOCK_OPERATION_TYPES} carries
 * `precondition.blockContentHash`.
 */
export const parseBlockGuardedFolioDocumentOperationBatch = (
  value: unknown,
): FolioBlockGuardedDocumentOperationBatch => {
  const batch = parseFolioDocumentOperationBatch(value);
  return holdsBlockGuards(batch) ? batch : unguardedOperation(batch);
};

/**
 * {@link parseFolioDocumentOperationBatch} for a caller whose read reaches
 * apply only through the batch. Under a `document` read the batch pins that
 * version as `precondition.documentVersion`, and the surface must compare it
 * with the live version before applying; a surface that cannot refuses the
 * batch. Under a `blocks` read every operation in
 * {@link FOLIO_GUARDED_BLOCK_OPERATION_TYPES} carries
 * `precondition.blockContentHash`.
 */
export const parseGuardedFolioDocumentOperationBatch = (
  value: unknown,
  proof: FolioDocumentOperationReadProof,
): FolioGuardedDocumentOperationBatch => {
  switch (proof.read) {
    case "document": {
      const batch = parseFolioDocumentOperationBatch(value);
      return batch.precondition?.documentVersion === proof.version
        ? { read: proof.read, version: proof.version, batch }
        : invalidBatch(
            "$.precondition.documentVersion",
            "expected the document version the batch was read at",
          );
    }
    case "blocks":
      return {
        read: proof.read,
        batch: parseBlockGuardedFolioDocumentOperationBatch(value),
      };
    default:
      proof satisfies never;
      return panic("Unhandled read proof", { proof });
  }
};

/**
 * `queued` is reported by a surface that routes the batch into a host-owned
 * review queue instead of applying it; the core apply path never produces it.
 */
export type FolioDocumentOperationStatus =
  "committed" | "previewed" | "rejected" | "queued";

export type FolioDocumentOperationRecovery =
  | "refreshDocument"
  | "narrowMatch"
  | "changeMode"
  | "changeTarget"
  | "removeOperation"
  | "inspectBatch"
  | "resolveTrackedChange"
  | "retryLater";

export type FolioDocumentOperationIssue = {
  operationId: string;
  operationIndex: number;
  path: `$.operations[${number}]`;
  code: FolioAIEditSkippedOperation["reason"];
  retryable: boolean;
  recovery: FolioDocumentOperationRecovery;
  canonicalRefusal?: FolioAIEditSkippedOperation["canonicalRefusal"];
  /** The skip's detail, when it has one; see {@link FolioAIEditSkippedOperation.message}. */
  message?: string;
};

export type FolioDocumentOperationStory =
  | "main"
  | { type: "header"; relationshipId: string }
  | { type: "footer"; relationshipId: string }
  | { type: "footnote"; noteId: number }
  | { type: "endnote"; noteId: number };

/** One typed target affected by a successfully applied document operation. */
export type FolioDocumentOperationAffectedTarget =
  | {
      type: "block";
      story: FolioDocumentOperationStory;
      blockId: string;
      effect: "updated" | "deleted" | "commented";
    }
  | {
      type: "textRange";
      range: FolioAITextRangeHandle;
      effect: "formatted" | "commented";
      story?: Exclude<FolioDocumentOperationStory, "main">;
    }
  | {
      type: "insertion";
      story: FolioDocumentOperationStory;
      anchorBlockId: string;
      position: "before" | "after";
      content:
        "block" | "signatureTable" | "table" | "tableRow" | "tableColumn";
    }
  | {
      type: "comment";
      commentId: number;
    }
  | {
      type: "tableRow";
      story: FolioDocumentOperationStory;
      anchorBlockId: string;
      effect: "deleted";
    }
  | {
      type: "tableColumn";
      story: FolioDocumentOperationStory;
      anchorBlockId: string;
      effect: "deleted";
    }
  | ({
      type: "tableCells";
      story: FolioDocumentOperationStory;
      anchorBlockId: string;
      effect: "merged";
    } & (
      | { endAnchorBlockId: string; rowCount?: never }
      | { rowCount: number; endAnchorBlockId?: never }
    ))
  | {
      type: "tableCell";
      story: FolioDocumentOperationStory;
      anchorBlockId: string;
      effect: "split";
    };

/** Input-ordered effect receipt for one successfully applied operation. */
export type FolioDocumentOperationReceipt = {
  operationId: string;
  operationIndex: number;
  affected: FolioDocumentOperationAffectedTarget[];
  /** Existing comments whose whole anchor this operation removes on acceptance. */
  retiredCommentIds?: readonly number[];
};

/** Opaque handle for undoing one committed document-operation batch. */
export type FolioDocumentOperationUndoHandle = {
  type: "documentOperationUndo";
  id: string;
};

/**
 * Why an undo was rejected: the handle is unknown or not the latest batch's,
 * the document changed after the batch, the story the batch edited is not
 * open, the session could not stage the batch's inverse, or the host did not
 * take the undone document.
 */
export type FolioDocumentOperationUndoFailureReason =
  | "unknownHandle"
  | "notLatest"
  | "documentChanged"
  | "storyUnavailable"
  | "inverseRefused"
  | "documentNotEditable";

export type FolioDocumentOperationUndoResult =
  | {
      status: "undone";
      undoHandle: FolioDocumentOperationUndoHandle;
    }
  | {
      status: "rejected";
      undoHandle: FolioDocumentOperationUndoHandle;
      reason: FolioDocumentOperationUndoFailureReason;
      /** What refused, when the session says (`inverseRefused`). */
      message?: string;
    };

/** One operation a host surface accepted into its own review queue rather than applying. */
export type FolioDocumentOperationQueuedOperation = {
  id: string;
};

/**
 * What every operation result carries, whichever status it reports. Exported
 * so the public API report shows these fields rather than a name it cannot
 * resolve.
 */
/** A paragraph and the content hash a batch left it with. */
export type FolioDocumentOperationParagraph = {
  story: FolioDocumentOperationStory;
  blockId: string;
  blockContentHash: string;
};

export type FolioDocumentOperationResultBase = {
  version: typeof FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;
  /**
   * Every paragraph of the batch's story whose `blockContentHash` differs
   * from the snapshot the batch was applied against, or that the snapshot
   * lacks, with the hash it has now. A hash read from that snapshot for a
   * paragraph not listed is still current, so a caller chains the next
   * guarded operation from it. A paragraph the batch removed is not listed:
   * `paragraphIdentity` names it, and a later operation on it is
   * `missingBlock`. Empty when nothing was committed.
   */
  paragraphs: FolioDocumentOperationParagraph[];
  applied: FolioAIEditAppliedOperation[];
  skipped: FolioAIEditSkippedOperation[];
  issues: FolioDocumentOperationIssue[];
  /** Successful effects in input-operation order; skipped operations are omitted. */
  receipts: FolioDocumentOperationReceipt[];
  /** Present when at least one operation triggered an automatic input normalization. */
  normalizations?: FolioAIEditNormalization[];
  /** Present when the execution surface can undo this committed batch. */
  undoHandle: FolioDocumentOperationUndoHandle | null;
  /**
   * First revision id a following batch may allocate against this document:
   * one past the last id this batch used, or the seed it started from when it
   * allocated none. A caller writing several batches into one package — one
   * per document story — must seed each from the previous batch's value, or
   * two stories claim the same `w:id`.
   *
   * The in-process applier always reports it. A host bridge that delegates to
   * an editor it does not control omits it rather than guessing a number a
   * caller would seed the next batch from.
   */
  nextRevisionId?: number;
};

/**
 * Discriminated on `status`: only a host review-queue surface reports
 * `"queued"`, and only that branch carries the `queued` list, so a consumer
 * narrowing on the status can never meet a contradictory payload.
 */
export type FolioDocumentOperationResult =
  | (FolioDocumentOperationResultBase & {
      status: "queued";
      /** Operations parked in the host review queue instead of applied. */
      queued: FolioDocumentOperationQueuedOperation[];
    })
  | (FolioDocumentOperationResultBase & {
      status: Exclude<FolioDocumentOperationStatus, "queued">;
      queued?: never;
    });

const recoveryByReason = {
  missingBlock: "refreshDocument",
  changedBlock: "refreshDocument",
  ambiguousFind: "narrowMatch",
  missingFind: "refreshDocument",
  unsupportedBlock: "changeTarget",
  unsupportedMode: "changeMode",
  atomicBatchRejected: "inspectBatch",
  preconditionFailed: "refreshDocument",
  staleRange: "refreshDocument",
  emptyOperation: "removeOperation",
  pendingParagraphPropertyChange: "resolveTrackedChange",
  pendingRunPropertyChange: "resolveTrackedChange",
  noopOperation: "removeOperation",
  documentVersionMismatch: "refreshDocument",
  documentNotEditable: "retryLater",
  payloadDoesNotFit: "changeTarget",
  removedContent: "refreshDocument",
  splitsCharacter: "changeTarget",
  protectedReference: "narrowMatch",
  missingStyle: "refreshDocument",
  missingNumbering: "refreshDocument",
  invalidResult: "refreshDocument",
  pendingDeletion: "resolveTrackedChange",
  pendingParagraphMarkDeletion: "resolveTrackedChange",
  pendingParagraphMarkInsertion: "resolveTrackedChange",
  pendingTableInsertion: "resolveTrackedChange",
  pendingTableChange: "resolveTrackedChange",
  existingRevisionConflict: "resolveTrackedChange",
  contentControlLock: "changeTarget",
  insideFieldInstruction: "changeTarget",
} as const satisfies Record<
  FolioAIEditSkippedOperation["reason"],
  FolioDocumentOperationRecovery
>;

export const getFolioDocumentOperationIssues = (
  operations: readonly FolioDocumentOperation[],
  skipped: readonly FolioAIEditSkippedOperation[],
): FolioDocumentOperationIssue[] => {
  const indexById = new Map<string, number>();
  operations.forEach(({ id }, index) => {
    indexById.set(id, index);
  });
  return skipped.map(({ id, reason, message, canonicalRefusal }) => {
    const operationIndex = indexById.get(id) ?? -1;
    return {
      operationId: id,
      operationIndex,
      path: `$.operations[${operationIndex}]`,
      code: reason,
      retryable:
        reason !== "emptyOperation" &&
        reason !== "noopOperation" &&
        reason !== "pendingParagraphPropertyChange" &&
        reason !== "pendingRunPropertyChange" &&
        reason !== "pendingDeletion" &&
        reason !== "pendingParagraphMarkDeletion" &&
        reason !== "pendingParagraphMarkInsertion" &&
        reason !== "pendingTableInsertion" &&
        reason !== "pendingTableChange" &&
        reason !== "existingRevisionConflict" &&
        // A lock refuses the same change to the same control every time.
        reason !== "contentControlLock" &&
        // Nor does the same place leave the field it is in.
        reason !== "insideFieldInstruction" &&
        // The same values never fit the same target; only a changed operation
        // can succeed.
        reason !== "payloadDoesNotFit" &&
        // A marker-cutting edit stays blocked until the match is narrowed.
        reason !== "protectedReference" &&
        // The same operation against the same document produces the same
        // unsaveable result; only a changed operation can succeed.
        reason !== "invalidResult",
      recovery: recoveryByReason[reason],
      ...(canonicalRefusal === undefined ? {} : { canonicalRefusal }),
      ...(message !== undefined && { message }),
    };
  });
};

const getPrimaryAffectedTarget = (
  operation: FolioDocumentOperation,
  story: FolioDocumentOperationStory,
): FolioDocumentOperationAffectedTarget => {
  switch (operation.type) {
    case "replaceInBlock":
    case "replaceBlock":
      return {
        type: "block",
        story,
        blockId: operation.blockId,
        effect: "updated",
      };
    case "replaceRange":
      return {
        type: "block",
        story,
        blockId: operation.range.blockId,
        effect: "updated",
      };
    case "commentOnRange":
      return {
        type: "textRange",
        range: operation.range,
        effect: "commented",
        ...(story !== "main" && { story }),
      };
    case "formatRange":
      return {
        type: "textRange",
        range: operation.range,
        effect: "formatted",
        ...(story !== "main" && { story }),
      };
    case "insertAfterBlock":
    case "insertBeforeBlock":
      return {
        type: "insertion",
        story,
        anchorBlockId: operation.blockId,
        position: operation.type === "insertBeforeBlock" ? "before" : "after",
        content: "block",
      };
    case "deleteBlock":
      return {
        type: "block",
        story,
        blockId: operation.blockId,
        effect: "deleted",
      };
    case "setBlockParagraphProperties":
    case "splitBlock":
    case "mergeBlockWithNext":
      // The paragraph mark moved, and it belongs to this block; the block the
      // break was taken from or given to is the one a caller navigates to.
      return {
        type: "block",
        story,
        blockId: operation.blockId,
        effect: "updated",
      };
    case "commentOnBlock":
      return {
        type: "block",
        story,
        blockId: operation.blockId,
        effect: "commented",
      };
    case "insertSignatureTable":
      return {
        type: "insertion",
        story,
        anchorBlockId: operation.blockId,
        position: operation.position ?? "after",
        content: "signatureTable",
      };
    case "insertTable":
      return {
        type: "insertion",
        story,
        anchorBlockId: operation.blockId,
        position: operation.position ?? "after",
        content: "table",
      };
    case "deleteTable":
      return {
        type: "block",
        story,
        blockId: operation.blockId,
        effect: "deleted",
      };
    case "insertTableRow":
      return {
        type: "insertion",
        story,
        anchorBlockId: operation.blockId,
        position: operation.position ?? "after",
        content: "tableRow",
      };
    case "deleteTableRow":
      return {
        type: "tableRow",
        story,
        anchorBlockId: operation.blockId,
        effect: "deleted",
      };
    case "insertTableColumn":
      return {
        type: "insertion",
        story,
        anchorBlockId: operation.blockId,
        position: operation.position ?? "after",
        content: "tableColumn",
      };
    case "deleteTableColumn":
      return {
        type: "tableColumn",
        story,
        anchorBlockId: operation.blockId,
        effect: "deleted",
      };
    case "mergeTableCells":
      return operation.rowCount !== undefined
        ? {
            type: "tableCells",
            story,
            anchorBlockId: operation.blockId,
            rowCount: operation.rowCount,
            effect: "merged",
          }
        : {
            type: "tableCells",
            story,
            anchorBlockId: operation.blockId,
            endAnchorBlockId: operation.endBlockId,
            effect: "merged",
          };
    case "splitTableCell":
      return {
        type: "tableCell",
        story,
        anchorBlockId: operation.blockId,
        effect: "split",
      };
    case "deleteNote":
      // The reference leaves the block; the note goes with it.
      return {
        type: "block",
        story,
        blockId: operation.blockId,
        effect: "updated",
      };
  }
};

/** Build deterministic affected-target receipts from operations and their applied entries. */
export const getFolioDocumentOperationReceipts = (
  operations: readonly FolioDocumentOperation[],
  applied: readonly FolioAIEditAppliedOperation[],
): FolioDocumentOperationReceipt[] =>
  getFolioDocumentOperationReceiptsForStory({
    operations,
    applied,
    story: "main",
  });

type GetFolioDocumentOperationReceiptsForStoryOptions = {
  operations: readonly FolioDocumentOperation[];
  applied: readonly FolioAIEditAppliedOperation[];
  story: FolioDocumentOperationStory;
};

export const getFolioDocumentOperationReceiptsForStory = ({
  operations,
  applied,
  story,
}: GetFolioDocumentOperationReceiptsForStoryOptions): FolioDocumentOperationReceipt[] => {
  const appliedById = new Map<string, FolioAIEditAppliedOperation>();
  applied.forEach((operation) => {
    appliedById.set(operation.id, operation);
  });
  const receipts: FolioDocumentOperationReceipt[] = [];
  operations.forEach((operation, operationIndex) => {
    const appliedOperation = appliedById.get(operation.id);
    if (!appliedOperation) {
      return;
    }
    const { paragraphIdentity } = appliedOperation;
    const affected: FolioDocumentOperationAffectedTarget[] = [];
    if (paragraphIdentity === undefined)
      affected.push(getPrimaryAffectedTarget(operation, story));
    else {
      switch (paragraphIdentity.type) {
        case "joined":
        case "deletedFinalHoldsPrevious":
          affected.push(
            {
              type: "block",
              story,
              blockId: paragraphIdentity.blockId,
              effect: "updated",
            },
            {
              type: "block",
              story,
              blockId: paragraphIdentity.retiredBlockId,
              effect: "deleted",
            },
          );
          break;
        case "retained":
          affected.push({
            type: "block",
            story,
            blockId: paragraphIdentity.blockId,
            effect: "updated",
          });
          break;
        default: {
          const unreachable: never = paragraphIdentity;
          return unreachable;
        }
      }
    }
    if (appliedOperation.commentId !== undefined) {
      affected.push({ type: "comment", commentId: appliedOperation.commentId });
    }
    const { retiredCommentIds } = appliedOperation;
    receipts.push({
      operationId: operation.id,
      operationIndex,
      affected,
      ...(retiredCommentIds !== undefined && { retiredCommentIds }),
    });
  });
  return receipts;
};

export type ApplyFolioDocumentOperationsOptions = {
  view: FolioAIEditView;
  snapshot: FolioAIEditSnapshot;
  batch: FolioDocumentOperationBatch;
  story?: FolioDocumentOperationStory;
  author?: string;
  createCommentId?: (text: string) => number;
  createUndoHandle?: () => FolioDocumentOperationUndoHandle;
  /** Omit to stamp revisions from the wall clock and the shared id cursor. */
  revisionStamp?: FolioRevisionStamp;
  /** Token size a replacement's redline is cut at. Word-level by default. */
  wordDiff?: FolioWordDiffOptions;
  /**
   * Tables and rows an `insertTable` / `insertTableRow` in the batch places
   * verbatim, by operation id. Outside the serialized batch because a table
   * node is not JSON: the contract still describes a table by its cell texts,
   * and an in-process caller that already holds the table — a comparison
   * copying the target document's — hands the whole thing over instead.
   */
  tableTemplates?: FolioTableTemplates;
  /**
   * What a replacement in the batch does with a highlight or `w:shd` the text
   * it replaces carries. Clearing it is the authoring default; a caller that
   * states the replacement's own run properties — a comparison reproducing the
   * revised document — keeps them instead.
   */
  replacementBackground?: FolioReplacementBackground;
  /** Required policy for undefined style and numbering references. */
  undefinedReferences: FolioUndefinedReferencePolicy;
  /**
   * Suggestion ids pending in the document's other stories. A suggested
   * operation without a `suggestionId` whose id names a pending suggestion
   * (in this story or one of these) gets a distinct suggestion id, reported
   * in its receipt, so it never folds into that earlier suggestion.
   */
  pendingSuggestionIds?: ReadonlySet<string>;
  /**
   * Keep every operation's suggestion id as given: the batch restages
   * suggestions that already carry their ids.
   */
  restagesSuggestions?: boolean;
};

/**
 * A suggested operation without a `suggestionId` is its own suggestion, named
 * by its id. An id a still pending suggestion already carries would fold the
 * two into one (accepted, rejected and exported together), so such an
 * operation gets a distinct id, and an operation of the batch grouping with it
 * by that id follows it.
 */
export const withDistinctSuggestionIds = (
  batch: FolioDocumentOperationBatch,
  pending: ReadonlySet<string>,
): FolioDocumentOperationBatch => {
  if (batch.mode !== "suggested" || pending.size === 0) return batch;
  const taken = new Set(pending);
  for (const operation of batch.operations) {
    if ("suggestionId" in operation && operation.suggestionId !== undefined)
      taken.add(operation.suggestionId);
  }
  const renamed = new Map<string, string>();
  for (const operation of batch.operations) {
    if (
      operation.type === "commentOnRange" ||
      ("suggestionId" in operation && operation.suggestionId !== undefined) ||
      !pending.has(operation.id)
    )
      continue;
    let ordinal = 2;
    while (taken.has(`${operation.id}#${String(ordinal)}`)) ordinal += 1;
    const suggestionId = `${operation.id}#${String(ordinal)}`;
    taken.add(suggestionId);
    renamed.set(operation.id, suggestionId);
  }
  if (renamed.size === 0) return batch;
  return {
    ...batch,
    operations: batch.operations.map((operation) => {
      if (operation.type === "commentOnRange") return operation;
      const grouped =
        "suggestionId" in operation && operation.suggestionId !== undefined
          ? renamed.get(operation.suggestionId)
          : renamed.get(operation.id);
      return grouped === undefined
        ? operation
        : { ...operation, suggestionId: grouped };
    }),
  };
};
