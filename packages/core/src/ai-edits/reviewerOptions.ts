/**
 * The options objects {@link FolioDocxReviewer}'s edit and review entries
 * take, as {@link assertFolioOptions} holds them. Each field list is bound to
 * its type, so an option added to a type without a field here fails to
 * compile.
 */

import { MAX_REVISION_ID } from "@stll/docx-core/model";

import type { FolioDocumentOperationBatch } from "../document-operations";
import {
  BOOLEAN_OPTION_RULE,
  findUnexpectedKey,
  type FolioOptionFields,
  type FolioOptionsSpec,
  isPlainObject,
  memberRule,
  objectRule,
  optionalOption,
  requiredOption,
  STRING_OPTION_RULE,
  valueRule,
} from "../strict-options";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import type { FolioRevisionStamp, FolioWordDiffOptions } from "./applyTypes";
import type {
  ApplyFolioAIEditsToBufferOptions,
  FolioApplyDocumentOperationsOptions,
  FolioApplyDocumentOperationsToStoryOptions,
  FolioApplyOperationsOptions,
  FolioDocxReviewer,
  FolioDocxReviewerOptions,
  FolioMatchStoryTableGeometryOptions,
  FolioReauthorInput,
  FolioRejectMode,
  FolioRejectOptions,
  FolioResolvedReviewedView,
  FolioResolveReviewedStoryOptions,
  FolioReviewerSaveOptions,
  FolioReviewReplyInput,
} from "./headless";
import type {
  TableCellCoordinate,
  TableGeometryPairing,
} from "./table-geometry";
import type { FolioAIEditApplyMode } from "./types";
import type { FolioUndefinedReferencePolicy } from "./undefinedReferences";
import type { WordDiffGranularity } from "./word-diff";

const UNDEFINED_REFERENCE_POLICIES = {
  refuse: true,
  keep: true,
} as const satisfies Record<FolioUndefinedReferencePolicy, true>;

const APPLY_MODES = {
  direct: true,
  "tracked-changes": true,
  suggested: true,
} as const satisfies Record<FolioAIEditApplyMode, true>;

const WORD_DIFF_GRANULARITY_DOMAIN = {
  word: true,
  character: true,
} as const satisfies Record<WordDiffGranularity, true>;

const REPLACEMENT_BACKGROUNDS = {
  clear: true,
  keep: true,
} as const satisfies Record<
  NonNullable<
    FolioApplyDocumentOperationsToStoryOptions["replacementBackground"]
  >,
  true
>;

const REJECT_MODES = {
  direct: true,
  tracked: true,
} as const satisfies Record<FolioRejectMode, true>;

const RESOLVED_VIEWS = {
  original: true,
  final: true,
} as const satisfies Record<FolioResolvedReviewedView, true>;

const SAVE_REPACK_POLICIES = {
  allow: true,
  refuse: true,
} as const satisfies Record<
  NonNullable<FolioReviewerSaveOptions["repack"]>,
  true
>;

const SAVE_REVIEW_HISTORY_POLICIES = {
  keep: true,
  omit: true,
} as const satisfies Record<
  NonNullable<FolioReviewerSaveOptions["reviewHistory"]>,
  true
>;

const REVIEWER_SESSIONS = {
  canonical: true,
} as const satisfies Record<HeadlessReviewerSession, true>;

const isNonNegativeSafeInteger = (value: unknown): boolean =>
  Number.isSafeInteger(value) && Number(value) >= 0;

// Array.every skips holes. The reviewer consumes every entry.
const arrayRule = (description: string, accepts: (entry: unknown) => boolean) =>
  valueRule(description, (value) => {
    if (!Array.isArray(value)) return false;
    const entries: readonly unknown[] = value;
    for (const entry of entries) if (!accepts(entry)) return false;
    return true;
  });

const SNAPSHOT_RULE = valueRule(
  "a snapshot from snapshot() or snapshotStory()",
  (value) =>
    isPlainObject(value) &&
    Array.isArray(value["blocks"]) &&
    isPlainObject(value["anchors"]),
);

const isStoryHandle = (value: unknown): boolean => {
  if (!isPlainObject(value)) return false;
  switch (value["type"]) {
    case "main":
      return findUnexpectedKey(value, ["type"]) === undefined;
    case "header":
    case "footer":
      return (
        findUnexpectedKey(value, ["type", "relationshipId"]) === undefined &&
        typeof value["relationshipId"] === "string"
      );
    case "footnote":
    case "endnote":
      return (
        findUnexpectedKey(value, ["type", "noteId"]) === undefined &&
        Number.isSafeInteger(value["noteId"])
      );
    default:
      return false;
  }
};

const STORY_RULE = valueRule(
  '{ type: "main" }, { type: "header" | "footer", relationshipId }, or { type: "footnote" | "endnote", noteId }',
  isStoryHandle,
);

const REVISION_STAMP_FIELDS = {
  date: requiredOption(STRING_OPTION_RULE),
  idSeed: requiredOption(
    valueRule("a non-negative integer", isNonNegativeSafeInteger),
  ),
} as const satisfies FolioOptionFields<FolioRevisionStamp>;

export const REVISION_STAMP_RULE = objectRule(REVISION_STAMP_FIELDS);

export const APPLY_MODE_RULE = memberRule(APPLY_MODES);

const WORD_DIFF_FIELDS = {
  granularity: optionalOption(memberRule(WORD_DIFF_GRANULARITY_DOMAIN)),
} as const satisfies FolioOptionFields<FolioWordDiffOptions>;

const APPLY_DOCUMENT_OPERATIONS_FIELDS = {
  undefinedReferences: requiredOption(memberRule(UNDEFINED_REFERENCE_POLICIES)),
  snapshot: optionalOption(SNAPSHOT_RULE),
  revisionStamp: optionalOption(REVISION_STAMP_RULE),
  wordDiff: optionalOption(objectRule(WORD_DIFF_FIELDS)),
} as const satisfies FolioOptionFields<FolioApplyDocumentOperationsOptions>;

const BATCH_FIELDS = {
  version: true,
  operations: true,
  mode: true,
  atomic: true,
  dryRun: true,
  precondition: true,
  existingRevisions: true,
} as const satisfies Record<keyof FolioDocumentOperationBatch, true>;

/** What to do with a batch field passed among the options. */
const batchFieldHints = (
  hint: (key: string) => string,
): Readonly<Record<string, string>> =>
  Object.fromEntries(
    Object.keys(BATCH_FIELDS).map((key) => [
      key,
      `${key} belongs in the batch: ${hint(key)}`,
    ]),
  );

export const APPLY_OPERATIONS_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.applyOperations",
  fields: {
    ...APPLY_DOCUMENT_OPERATIONS_FIELDS,
    mode: optionalOption(APPLY_MODE_RULE),
  } as const satisfies FolioOptionFields<FolioApplyOperationsOptions>,
  misplaced: batchFieldHints(
    (key) =>
      `call applyDocumentOperations({ version, operations, ${key} }, options)`,
  ),
};

export const APPLY_DOCUMENT_OPERATIONS_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.applyDocumentOperations",
  fields: APPLY_DOCUMENT_OPERATIONS_FIELDS,
  misplaced: batchFieldHints(
    (key) => `pass { ...batch, ${key} } as the first argument`,
  ),
};

export const APPLY_DOCUMENT_OPERATIONS_TO_STORY_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.applyDocumentOperationsToStory",
  fields: {
    ...APPLY_DOCUMENT_OPERATIONS_FIELDS,
    story: requiredOption(STORY_RULE),
    // The batch parser holds the batch to its own contract.
    batch: requiredOption(
      valueRule("a document operation batch", isPlainObject),
    ),
    tableTemplates: optionalOption(
      valueRule(
        "a Map of table nodes by operation id",
        (value) => value instanceof Map,
      ),
    ),
    replacementBackground: optionalOption(memberRule(REPLACEMENT_BACKGROUNDS)),
  } as const satisfies FolioOptionFields<FolioApplyDocumentOperationsToStoryOptions>,
  misplaced: batchFieldHints((key) => `pass batch: { ...batch, ${key} }`),
};

export const REVIEWER_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.fromBuffer",
  fields: {
    author: optionalOption(STRING_OPTION_RULE),
    password: optionalOption(STRING_OPTION_RULE),
    reservedRevisionIds: optionalOption(
      arrayRule(
        "an array of revision ids",
        (id) => isNonNegativeSafeInteger(id) && Number(id) <= MAX_REVISION_ID,
      ),
    ),
    session: optionalOption(memberRule(REVIEWER_SESSIONS)),
  } as const satisfies FolioOptionFields<FolioDocxReviewerOptions>,
};

export const APPLY_AI_EDITS_TO_BUFFER_OPTIONS: FolioOptionsSpec = {
  entry: "applyFolioAIEditsToBuffer",
  fields: {
    author: optionalOption(STRING_OPTION_RULE),
    mode: optionalOption(APPLY_MODE_RULE),
    snapshot: optionalOption(SNAPSHOT_RULE),
    session: optionalOption(memberRule(REVIEWER_SESSIONS)),
  } as const satisfies FolioOptionFields<ApplyFolioAIEditsToBufferOptions>,
};

const rejectOptions = (entry: string): FolioOptionsSpec => ({
  entry,
  fields: {
    mode: optionalOption(memberRule(REJECT_MODES)),
    date: optionalOption(STRING_OPTION_RULE),
  } as const satisfies FolioOptionFields<FolioRejectOptions>,
  refine: (value) =>
    value["date"] !== undefined && value["mode"] !== "tracked"
      ? {
          path: "$.date",
          reason:
            'date applies only to a tracked rejection; pass mode: "tracked" or leave date out',
        }
      : null,
});

export const REJECT_CHANGE_OPTIONS = rejectOptions(
  "FolioDocxReviewer.rejectChange",
);
export const REJECT_CHANGES_OPTIONS = rejectOptions(
  "FolioDocxReviewer.rejectChanges",
);
export const REJECT_ALL_OPTIONS = rejectOptions("FolioDocxReviewer.rejectAll");

export const ACCEPT_SUGGESTION_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.acceptSuggestion",
  fields: {
    author: optionalOption(STRING_OPTION_RULE),
  } as const satisfies FolioOptionFields<
    NonNullable<Parameters<FolioDocxReviewer["acceptSuggestion"]>[1]>
  >,
};

export const RESOLVE_COMMENT_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.resolveComment",
  fields: {
    resolved: optionalOption(BOOLEAN_OPTION_RULE),
  } as const satisfies FolioOptionFields<
    NonNullable<Parameters<FolioDocxReviewer["resolveComment"]>[1]>
  >,
};

export const REPLY_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.replyTo",
  fields: {
    text: requiredOption(STRING_OPTION_RULE),
    author: optionalOption(STRING_OPTION_RULE),
    initials: optionalOption(STRING_OPTION_RULE),
    date: optionalOption(STRING_OPTION_RULE),
  } as const satisfies FolioOptionFields<FolioReviewReplyInput>,
};

export const REAUTHOR_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.reauthorChanges",
  fields: {
    author: requiredOption(STRING_OPTION_RULE),
    date: optionalOption(STRING_OPTION_RULE),
  } as const satisfies FolioOptionFields<FolioReauthorInput>,
};

export const DELETE_COMMENTS_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.deleteComments",
  fields: {
    ids: optionalOption(
      arrayRule("an array of comment ids", Number.isSafeInteger),
    ),
    author: optionalOption(STRING_OPTION_RULE),
  } as const satisfies FolioOptionFields<
    Parameters<FolioDocxReviewer["deleteComments"]>[0]
  >,
  refine: (value) =>
    (value["ids"] === undefined) === (value["author"] === undefined)
      ? { path: "$", reason: "expected exactly one of ids or author" }
      : null,
};

export const RESOLVE_REVIEWED_STORY_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.resolveReviewedStory",
  fields: {
    story: optionalOption(STORY_RULE),
    view: requiredOption(memberRule(RESOLVED_VIEWS)),
  } as const satisfies FolioOptionFields<FolioResolveReviewedStoryOptions>,
};

const TABLE_CELL_COORDINATE_KEYS = {
  tableIndex: true,
  rowIndex: true,
  cellIndex: true,
} as const satisfies Record<keyof TableCellCoordinate, true>;

const TABLE_GEOMETRY_PAIRING_KEYS = {
  base: true,
  target: true,
} as const satisfies Record<keyof TableGeometryPairing, true>;

/** A plain object holding exactly `keys`, each value accepted. */
const holdsExactly = (
  value: unknown,
  keys: Readonly<Record<string, true>>,
  accepts: (member: unknown) => boolean,
): boolean => {
  const names = Object.keys(keys);
  return (
    isPlainObject(value) &&
    findUnexpectedKey(value, names) === undefined &&
    names.every((name) => accepts(value[name]))
  );
};

const isTableCellCoordinate = (value: unknown): boolean =>
  holdsExactly(value, TABLE_CELL_COORDINATE_KEYS, isNonNegativeSafeInteger);

const isTableGeometryPairing = (value: unknown): boolean =>
  holdsExactly(value, TABLE_GEOMETRY_PAIRING_KEYS, isTableCellCoordinate);

export const MATCH_STORY_TABLE_GEOMETRY_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.matchStoryTableGeometry",
  fields: {
    story: optionalOption(STORY_RULE),
    targetTables: requiredOption(
      valueRule(
        "a Map of table nodes by table index",
        (value) => value instanceof Map,
      ),
    ),
    pairings: requiredOption(
      arrayRule("an array of cell pairings", isTableGeometryPairing),
    ),
    revisionStamp: requiredOption(REVISION_STAMP_RULE),
  } as const satisfies FolioOptionFields<FolioMatchStoryTableGeometryOptions>,
};

export const SAVE_OPTIONS: FolioOptionsSpec = {
  entry: "FolioDocxReviewer.save",
  fields: {
    repack: optionalOption(memberRule(SAVE_REPACK_POLICIES)),
    reviewHistory: optionalOption(memberRule(SAVE_REVIEW_HISTORY_POLICIES)),
  } as const satisfies FolioOptionFields<FolioReviewerSaveOptions>,
};
