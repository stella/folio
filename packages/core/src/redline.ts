const GenerateRedlineDocxResourceImportErrorBase: TaggedErrorClass<"GenerateRedlineDocxResourceImportError"> =
  TaggedError("GenerateRedlineDocxResourceImportError");

const InvalidGenerateRedlineDocxOptionsErrorBase: TaggedErrorClass<"InvalidGenerateRedlineDocxOptionsError"> =
  TaggedError("InvalidGenerateRedlineDocxOptionsError");

/**
 * Compare two `.docx` buffers and produce a third buffer whose differences
 * are represented as tracked changes.
 *
 * The comparison is the structural one {@link compareDocx} runs: a story is
 * aligned as runs of body text and whole tables, a table's rows by similarity
 * and a row's cells by position, so an added or removed row is a tracked row
 * insertion or deletion and a new table arrives as a table. Aligning every
 * paragraph in one flat pass instead put a new row's cell text into whichever
 * paragraph followed it, inside another cell or out in the body, and the
 * redline accepted to a document whose tables had lost their structure.
 *
 * Unlike {@link compareDocx}, the redline is returned even when its round trip
 * could not be proven; `verification` says which invariants did not hold.
 * Package parts that exist on only one side are reported because creating or
 * removing those parts is a distinct package-level operation.
 *
 * @packageDocumentation
 */

import { panic, TaggedError, type TaggedErrorClass } from "better-result";

import {
  type FolioDocumentStoryHandle,
  FolioDocxReviewer,
  type FolioResolvedReviewedView,
  getFolioDocxComparisonAccess,
  isFolioResolvedReviewedView,
} from "./ai-edits/headless";
import type {
  FolioAIEditAppliedOperation,
  FolioAIEditSkippedOperation,
} from "./ai-edits/types";
import {
  applyComparison,
  parseComparison,
  type ParsedComparison,
  planComparison,
  serializeComparison,
} from "./compare/compare";
import { MISSING_NOTE_DETAIL } from "./compare/inline-atoms";
import {
  type CompareChange,
  CompareDocxOperationLimitError,
  CompareDocxRoundTripError,
  type CompareUnsupportedPart,
} from "./compare/types";
import type { CompareVerification } from "./compare/verification";
import {
  type FolioDocumentPrivacyOptions,
  type FolioDocumentPrivacyReport,
  resolveFolioDocumentPrivacyTransforms,
  rewriteDocxMetadataPrivacy,
} from "./docx/metadataPrivacy";
import { GenerateRedlineDocxOperationLimitError } from "./redlineOperationLimit";
import type { HeadlessReviewerSession } from "./types/canonicalCapabilities";

/** Options for {@link generateRedlineDocx}. */
export type GenerateRedlineDocxOptions = {
  /** Author recorded on the generated tracked changes. (default: `"folio compare"`) */
  author?: string;
  /** Resolved base input state. (default: `"final"`) */
  baseView?: FolioResolvedReviewedView;
  /** Resolved revised input state. (default: `"final"`) */
  revisedView?: FolioResolvedReviewedView;
  /** Optional output-only package-metadata privacy transforms. */
  privacy?: FolioDocumentPrivacyOptions;
  /** The engine both documents are read and compared on, as a reviewer's `session` names it. */
  session?: HeadlessReviewerSession;
  /** ISO-8601 date stamped on the generated changes. (default: the current time) */
  timestamp?: string;
};

/** Raised when a resolved input view is not `"original"` or `"final"`. */
export class InvalidGenerateRedlineDocxOptionsError extends InvalidGenerateRedlineDocxOptionsErrorBase<{
  message: string;
  option: "baseView" | "revisedView";
  receivedValue: unknown;
}> {}

/** Raised before body operations when revised resources cannot be imported atomically. */
export class GenerateRedlineDocxResourceImportError extends GenerateRedlineDocxResourceImportErrorBase<{
  message: string;
  detail: string;
}> {}

/** A document story that could not be represented in the generated redline. */
export type GenerateRedlineUnprocessedStory = {
  /** Story in the base package, or `null` when it exists only in the revision. */
  baseStory: FolioDocumentStoryHandle | null;
  /** Story in the revised package, or `null` when it exists only in the base. */
  revisedStory: FolioDocumentStoryHandle | null;
  /**
   * Why the story could not be represented in the generated redline: it
   * exists on one side only, it cannot be edited, or it holds content the
   * comparison does not model.
   */
  reason:
    | "missing-base-story"
    | "missing-revised-story"
    | "story-not-editable"
    | "unsupported-content";
};

/** A source-undefined style cleared so it cannot acquire unrelated base meaning. */
export type GenerateRedlineReferenceWarning = {
  /** Position in the revised story's ProseMirror projection. */
  paragraphPosition: number;
  story: FolioDocumentStoryHandle;
  kind: "style";
  id: string;
};

/** Result of {@link generateRedlineDocx}. */
export type GenerateRedlineDocxResult = {
  /** The base package with generated tracked changes. */
  buffer: ArrayBuffer;
  /** Operations applied across every matched story. */
  applied: FolioAIEditAppliedOperation[];
  /** Block operations that could not be applied. */
  skipped: FolioAIEditSkippedOperation[];
  /** Undefined source references cleared to avoid binding to a base definition. */
  referenceWarnings: GenerateRedlineReferenceWarning[];
  /** Package parts that could not be represented as story-scoped edits. */
  unprocessedStories: GenerateRedlineUnprocessedStory[];
  /** Privacy transforms applied to the generated package. */
  privacyReport: FolioDocumentPrivacyReport;
  /** The differences the redline carries, as {@link compareDocx} lists them. */
  changes: readonly CompareChange[];
  /** Whether accepting the redline reproduces the revision and rejecting it the base. */
  verification: CompareVerification;
};

const resolveInputView = (
  value: unknown,
  option: "baseView" | "revisedView",
): FolioResolvedReviewedView => {
  if (value === undefined) {
    return "final";
  }
  if (!isFolioResolvedReviewedView(value)) {
    throw new InvalidGenerateRedlineDocxOptionsError({
      message: `${option} must be original or final.`,
      option,
      receivedValue: value,
    });
  }
  return value;
};

/**
 * The package as the requested view reads it. The comparison reads the final
 * view of both sides itself, so only an original view is resolved here.
 */
const packageInView = async (
  buffer: ArrayBuffer,
  view: FolioResolvedReviewedView,
  session: HeadlessReviewerSession | undefined,
): Promise<ArrayBuffer> => {
  if (view === "final") return buffer;
  const reviewer = await FolioDocxReviewer.fromBuffer(buffer, {
    ...(session === undefined ? {} : { session }),
  });
  for (const { handle } of reviewer.listStories()) {
    if (!reviewer.resolveReviewedStory({ story: handle, view })) {
      panic("A listed story could not be resolved");
    }
  }
  return await reviewer.toBuffer();
};

const UNPROCESSED_REASON = {
  "story-missing-in-base": "missing-base-story",
  "story-missing-in-target": "missing-revised-story",
  "story-not-editable": "story-not-editable",
  "unsupported-content": "unsupported-content",
} as const satisfies Record<
  CompareUnsupportedPart["reason"],
  GenerateRedlineUnprocessedStory["reason"]
>;

/**
 * The revised paragraphs whose style the revision names but never defines
 * while the base does: the comparison drops each such reference rather than
 * let it take the base's unrelated definition, and says so here.
 */
const clearedStyleWarnings = ({
  reviewer,
  targetReviewer,
  pairs,
}: ParsedComparison): GenerateRedlineReferenceWarning[] => {
  const definedStyles = (side: FolioDocxReviewer) =>
    new Set(
      getFolioDocxComparisonAccess(side)
        .styleDefinitions()
        ?.styles.map(({ styleId }) => styleId),
    );
  const baseStyles = definedStyles(reviewer);
  const revisedStyles = definedStyles(targetReviewer);
  return pairs.flatMap(({ baseStory, targetStory }) => {
    const snapshot = targetReviewer.snapshotStory(targetStory);
    if (!snapshot) return [];
    return snapshot.blocks.flatMap((block) => {
      if (block.kind === "diagnostic") return [];
      const { styleId } = block;
      const anchor = snapshot.anchors[block.id];
      if (
        styleId === undefined ||
        anchor === undefined ||
        revisedStyles.has(styleId) ||
        !baseStyles.has(styleId)
      )
        return [];
      return [
        {
          paragraphPosition: anchor.from,
          story: baseStory,
          kind: "style",
          id: styleId,
        } as const,
      ];
    });
  });
};

const limitError = () =>
  new GenerateRedlineDocxOperationLimitError({
    message: "The document comparison exceeds the generated operation limit.",
  });

/** Compare two buffers and return tracked changes for every matched editable story. */
export const generateRedlineDocx = async (
  base: ArrayBuffer,
  revised: ArrayBuffer,
  options: GenerateRedlineDocxOptions = {},
): Promise<GenerateRedlineDocxResult> => {
  const baseView = resolveInputView(options.baseView, "baseView");
  const revisedView = resolveInputView(options.revisedView, "revisedView");
  const privacyTransforms = resolveFolioDocumentPrivacyTransforms(
    options.privacy?.transforms ?? [],
  );
  const { session } = options;
  const [baseInput, revisedInput] = await Promise.all([
    packageInView(base, baseView, session),
    packageInView(revised, revisedView, session),
  ]);
  const parsed = await parseComparison(baseInput, revisedInput, {
    author: options.author ?? "folio compare",
    timestamp: options.timestamp ?? new Date().toISOString(),
    ...(session === undefined ? {} : { session }),
  });
  if (parsed.isErr()) throw parsed.error;
  // The revision's styles and numbering are imported before any story is
  // written; one that cannot be imported would bind the redline's paragraphs
  // to the base's unrelated definitions, so nothing is written.
  const { styleImportFailure, numberingStage } = parsed.value;
  if (styleImportFailure !== undefined || numberingStage === "conflict") {
    const detail =
      styleImportFailure ??
      "target numbering definitions cannot be imported without changing existing references";
    throw new GenerateRedlineDocxResourceImportError({
      message: `The revised style/numbering closure cannot be imported: ${detail}`,
      detail,
    });
  }
  const planned = planComparison(parsed.value);
  if (planned.isErr()) throw limitError();
  const applied = applyComparison(parsed.value, planned.value);
  if (applied.isErr()) {
    throw CompareDocxOperationLimitError.is(applied.error)
      ? limitError()
      : applied.error;
  }
  const { verification } = applied.value;
  // A reference to a note the base does not have stays the marker text the
  // operations wrote, which reads as a reference and is none.
  const missingNote =
    verification.status === "unverified"
      ? verification.failures.find(
          ({ detail }) => detail === MISSING_NOTE_DETAIL,
        )
      : undefined;
  if (missingNote !== undefined && verification.status === "unverified") {
    throw new CompareDocxRoundTripError({
      message: `The generated tracked changes do not satisfy ${missingNote.invariant}: ${missingNote.detail}`,
      story: missingNote.story,
      invariant: missingNote.invariant,
      cause: missingNote.cause,
      failures: verification.failures,
    });
  }
  const serialized = await serializeComparison(parsed.value, applied.value);
  if (serialized.isErr()) throw serialized.error;

  const privacyResult =
    privacyTransforms.length === 0
      ? {
          buffer: serialized.value,
          privacyReport: {
            appliedTransforms: [],
            removedMetadataProperties: [],
          },
        }
      : await rewriteDocxMetadataPrivacy(serialized.value, {
          transforms: privacyTransforms,
        });
  return {
    buffer: privacyResult.buffer,
    applied: [...applied.value.applied],
    skipped: [...applied.value.skipped],
    referenceWarnings: clearedStyleWarnings(parsed.value),
    unprocessedStories: parsed.value.unsupported.map(
      ({ reason, baseStory, targetStory }) => ({
        baseStory,
        revisedStory: targetStory,
        reason: UNPROCESSED_REASON[reason],
      }),
    ),
    privacyReport: privacyResult.privacyReport,
    changes: applied.value.changes,
    verification,
  };
};
