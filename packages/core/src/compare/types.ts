const CompareDocxFinalParagraphMarkErrorBase: TaggedErrorClass<"CompareDocxFinalParagraphMarkError"> =
  TaggedError("CompareDocxFinalParagraphMarkError");

const CompareDocxOperationLimitErrorBase: TaggedErrorClass<"CompareDocxOperationLimitError"> =
  TaggedError("CompareDocxOperationLimitError");

const CompareDocxRoundTripErrorBase: TaggedErrorClass<"CompareDocxRoundTripError"> =
  TaggedError("CompareDocxRoundTripError");

const CompareDocxApplyErrorBase: TaggedErrorClass<"CompareDocxApplyError"> =
  TaggedError("CompareDocxApplyError");

/**
 * Public vocabulary of {@link ./compare.compareDocx}: the change list, the
 * options that pin its output, and the failures it reports.
 */

import { TaggedError, type TaggedErrorClass } from "better-result";

import { XmlResourceLimitError } from "@stll/docx-core/xml/limits";

import type {
  FolioDocumentStoryHandle,
  FolioNumberingLevel,
} from "../ai-edits/headless";
import type {
  FolioAIBlockParagraphProperties,
  FolioAIBlockTableLocation,
  FolioAIEditSkippedOperation,
} from "../ai-edits/types";
import type { WordDiffGranularity } from "../ai-edits/word-diff";
import { DocxArchiveError } from "../docx/server/boundedArchive";
import { DocxSecurityError } from "../docx/unzip";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import type { FolioContentFormatRange } from "./content-types";
import type {
  CompareVerification,
  CompareVerificationCause,
  CompareVerificationFailure,
  CompareVerificationInvariant,
  FinalParagraphMarkRevision,
} from "./verification";

/** Revision encoding requested for the generated package. */
export const COMPARE_REVISION_FORMATS = ["word", "folio-exact"] as const;

export type CompareRevisionFormat = (typeof COMPARE_REVISION_FORMATS)[number];

/** Everything {@link compareDocx} needs; nothing it reads from the ambient clock. */
export type CompareDocxOptions = {
  /** Author recorded on every generated tracked change. */
  author: string;
  /**
   * ISO-8601 date stamped on every generated tracked change. Required rather
   * than defaulted so a caller cannot get a nondeterministic package by
   * omission; pass the base document's own timestamp, a release date, or a
   * fixed epoch.
   */
  timestamp: string;
  /**
   * What to do when the round-trip self-check cannot prove the result.
   *
   * `"refuse"` (default) returns a {@link CompareDocxRoundTripError}: a
   * redline that reads plausibly and is wrong is worse than no redline.
   * `"emit"` returns the redline anyway, with `verification` naming every
   * invariant that did not hold, for a caller that would rather show its best
   * attempt and say what is missing. A reference to a note the base document
   * does not have is refused either way: the redline would carry its marker
   * as text that reads like a reference.
   */
  onUnverified?: "refuse" | "emit";
  /**
   * Token size a changed paragraph's redline is cut at: `"word"` (default)
   * marks whole words, `"character"` marks the changed letters inside one.
   *
   * Case and whitespace normalization are not options here, though
   * `diffWordSegments` offers them: a comparison that leaves a difference
   * unmarked does not accept back to the target, and the round trip is the
   * one thing this call promises.
   */
  granularity?: WordDiffGranularity;
  /**
   * Revision encoding: `"word"` (default) uses only standard OOXML revision
   * markup. `"folio-exact"` preserves Folio-only review history that must be
   * resolved before the package is handed to Word.
   */
  revisionFormat?: CompareRevisionFormat;
  /** The engine both documents are read and compared on, as a reviewer's `session` names it. */
  session?: HeadlessReviewerSession;
};

/** Where one change sits in the base or target document. */
export type CompareChangeLocation = {
  story: FolioDocumentStoryHandle;
  /** Innermost table cell, when the change is inside a table. */
  cell?: FolioAIBlockTableLocation;
};

/**
 * One difference between the two documents, in target-document order with
 * base-only entries slotted where they sat. Every variant is plain JSON, so a
 * caller can hand the list to an agent instead of the package.
 *
 * A `move` is reported, not represented: the tracked-change grammar has no
 * "this paragraph came from there" mark that Word round-trips, so the buffer
 * carries a deletion at the source and an insertion at the destination while
 * the change list keeps the relocation visible.
 */
export type CompareChange =
  | {
      kind: "insert";
      location: CompareChangeLocation;
      /** Id of the inserted block in the target document. */
      targetBlockId: string;
      after: string;
    }
  | {
      kind: "delete";
      location: CompareChangeLocation;
      baseBlockId: string;
      before: string;
    }
  | {
      kind: "replace";
      location: CompareChangeLocation;
      baseBlockId: string;
      targetBlockId: string;
      before: string;
      after: string;
    }
  | {
      kind: "move";
      location: CompareChangeLocation;
      /** The block's id where it sat in the base document. */
      baseBlockId: string;
      /** The same content's id where it sits in the target document. */
      targetBlockId: string;
      text: string;
    }
  /**
   * One paragraph became two: a paragraph mark was inserted and no words
   * changed. Reported as its own kind so a reader is not told the tail was
   * newly written.
   */
  | {
      kind: "split";
      location: CompareChangeLocation;
      baseBlockId: string;
      /** The two blocks the base block became, in target order. */
      targetBlockIds: readonly string[];
      text: string;
    }
  /** Two paragraphs became one: a paragraph mark was deleted. */
  | {
      kind: "merge";
      location: CompareChangeLocation;
      /** The two blocks that became one, in base order. */
      baseBlockIds: readonly string[];
      targetBlockId: string;
      text: string;
    }
  /**
   * A paragraph property moved and no words did: a list item demoted a level,
   * a paragraph restyled. Written as `w:pPrChange`, so rejecting restores the
   * whole previous property set the way Word does.
   */
  | {
      kind: "paragraph-format";
      location: CompareChangeLocation;
      baseBlockId: string;
      targetBlockId: string;
      /** Only the properties that differ, set to the target document's value. */
      properties: FolioAIBlockParagraphProperties;
    }
  /** The body-level section properties changed. */
  | {
      kind: "section-properties";
      location: CompareChangeLocation;
    }
  /** Full authored run properties changed beyond the neutral inline patch. */
  | {
      kind: "run-format";
      location: CompareChangeLocation;
      targetBlockId: string;
      text: string;
    }
  /** A field, image, or page break changed while the surrounding text stayed the same. */
  | {
      kind: "inline-atom";
      location: CompareChangeLocation;
      targetBlockId: string;
      text: string;
    }
  | {
      kind: "format";
      location: CompareChangeLocation;
      baseBlockId: string;
      targetBlockId: string;
      text: string;
      ranges: readonly FolioContentFormatRange[];
    }
  | {
      kind: "table-row-insert";
      location: CompareChangeLocation;
      tableIndex: number;
      /** Row index in the target document's table. */
      rowIndex: number;
      /** The new row's cell texts, in physical cell order. */
      cells: readonly string[];
      targetBlockIds: readonly string[];
    }
  /**
   * A numbering definition that differs. It carries no `location`: numbering
   * lives in the package, not in a story, and one definition governs every
   * list that references it.
   *
   * Reported and not represented. A renumbering that FOLLOWS from an edit —
   * an item inserted, so the ones below it count on — is already shown
   * as-if-accepted, because labels are rendered from these definitions rather
   * than stored on the paragraphs. A definition that itself changed is a
   * different thing, and OOXML has no tracked-change grammar for it: Word
   * does not track `numbering.xml` either.
   */
  | {
      kind: "numbering";
      numId: number;
      level: number;
      /** `null` when the target added this level. */
      before: FolioNumberingLevel | null;
      /** `null` when the target dropped it. */
      after: FolioNumberingLevel | null;
    }
  /** A whole table the target added. */
  | {
      kind: "table-insert";
      location: CompareChangeLocation;
      tableIndex: number;
      /** Cell texts row by row, in physical cell order. */
      rows: readonly (readonly string[])[];
      targetBlockIds: readonly string[];
    }
  /** A whole table the target dropped. */
  | {
      kind: "table-delete";
      location: CompareChangeLocation;
      tableIndex: number;
      rows: readonly (readonly string[])[];
      baseBlockIds: readonly string[];
    }
  | {
      kind: "table-row-delete";
      location: CompareChangeLocation;
      tableIndex: number;
      /** Row index in the base document's table. */
      rowIndex: number;
      cells: readonly string[];
      baseBlockIds: readonly string[];
    }
  | {
      kind: "table-column-insert";
      location: CompareChangeLocation;
      tableIndex: number;
      /** Grid-column index in the target table. */
      columnIndex: number;
      /** Newly created physical-cell text in row order. */
      cells: readonly string[];
      targetBlockIds: readonly string[];
    }
  | {
      kind: "table-column-delete";
      location: CompareChangeLocation;
      tableIndex: number;
      /** Grid-column index in the base table. */
      columnIndex: number;
      cells: readonly string[];
      baseBlockIds: readonly string[];
    };

/** Why a part of the package is absent from `changes`. */
export const COMPARE_UNSUPPORTED_REASONS: readonly [
  "story-missing-in-base",
  "story-missing-in-target",
  "story-not-editable",
  "unsupported-content",
] = Object.freeze([
  /** The story exists only in the target package; creating a part is not a text edit. */
  "story-missing-in-base",
  /** The story exists only in the base package. */
  "story-missing-in-target",
  /** The story is present on both sides but carries no editable state. */
  "story-not-editable",
  /** A preserved w:altChunk payload cannot be interpreted by comparison. */
  "unsupported-content",
] as const);

export type CompareUnsupportedReason =
  (typeof COMPARE_UNSUPPORTED_REASONS)[number];

/**
 * A package part the comparison did not cover. Reported rather than dropped so
 * a caller can tell "no differences" from "not looked at".
 */
export type CompareUnsupportedPart = {
  reason: CompareUnsupportedReason;
  baseStory: FolioDocumentStoryHandle | null;
  targetStory: FolioDocumentStoryHandle | null;
};

/**
 * What a consumer can do with the returned revision package.
 *
 * Word can save standard OOXML revisions. It strips Folio's final-section
 * reference history on an ordinary save, so a caller must resolve that history
 * in Folio before handing a `requires-folio` package to Word when exactness
 * matters.
 */
export type CompareCompatibility =
  | { status: "standard-ooxml" }
  | {
      status: "requires-folio";
      reasons: readonly [CompareFolioRequirement, ...CompareFolioRequirement[]];
    };

export type CompareFolioRequirement =
  "section-reference-history" | "terminal-table-carrier";

export type CompareResult = {
  /** The base package carrying the generated tracked changes. */
  buffer: ArrayBuffer;
  changes: readonly CompareChange[];
  /**
   * Whether the round trip was proven. Always `verified` unless the call asked
   * for `onUnverified: "emit"`, which is the only way an unproven redline is
   * returned at all.
   */
  verification: CompareVerification;
  /** The consumer compatibility of the generated revision encoding. */
  compatibility: CompareCompatibility;
  unsupported: readonly CompareUnsupportedPart[];
};

const InvalidCompareDocxOptionsErrorBase: TaggedErrorClass<"InvalidCompareDocxOptionsError"> =
  TaggedError("InvalidCompareDocxOptionsError");

export class InvalidCompareDocxOptionsError extends InvalidCompareDocxOptionsErrorBase<{
  message: string;
  option: "timestamp" | "revisionFormat";
  receivedValue: unknown;
}> {}

const CompareDocxParseErrorBase: TaggedErrorClass<"CompareDocxParseError"> =
  TaggedError("CompareDocxParseError");

/** A package resource bound an input passed, as the bound's own reader names it. */
export type CompareDocxInputLimitError =
  DocxArchiveError | XmlResourceLimitError | DocxSecurityError;

/**
 * Why an input package was refused: it passed a package resource bound (entry
 * count, inflated size, compression ratio, XML depth, element count, a DTD), or
 * it does not read as a document for another reason, an entry path outside the
 * package among them.
 */
export type CompareDocxInputRefusal =
  { type: "limit"; error: CompareDocxInputLimitError } | { type: "unreadable" };

export class CompareDocxParseError extends CompareDocxParseErrorBase<{
  message: string;
  side: "base" | "target";
  refusal: CompareDocxInputRefusal;
  cause: unknown;
}> {}

/** Guard against a cause chain that loops or is pathologically deep. */
const MAX_CAUSE_DEPTH = 16;

const ARCHIVE_LOAD_FAILURES: ReadonlySet<DocxArchiveError["reason"]> = new Set([
  "load-failed",
  "invalid-options",
]);

/** The first package resource bound named in `cause`'s chain, outermost first. */
const inputLimitErrorIn = (
  cause: unknown,
): CompareDocxInputLimitError | undefined => {
  let current = cause;
  for (let depth = 0; depth < MAX_CAUSE_DEPTH; depth += 1) {
    if (
      (current instanceof DocxArchiveError &&
        !ARCHIVE_LOAD_FAILURES.has(current.reason)) ||
      current instanceof XmlResourceLimitError ||
      (current instanceof DocxSecurityError &&
        current.reason === "resource-limit")
    ) {
      return current;
    }
    if (!(current instanceof Error)) return undefined;
    current = current.cause;
  }
  return undefined;
};

/** The innermost message in `cause`'s chain: the one that names the problem. */
const innermostMessage = (cause: unknown): string => {
  let message = cause instanceof Error ? cause.message : String(cause);
  let current = cause;
  for (let depth = 0; depth < MAX_CAUSE_DEPTH; depth += 1) {
    if (!(current instanceof Error)) break;
    message = current.message;
    current = current.cause;
  }
  return message;
};

/**
 * A parse failure that names what refused the package: the resource bound it
 * passed when one did, else the reader's own reason. Every input refusal of a
 * comparison is built here, so a caller branches on {@link CompareDocxInputRefusal}
 * the same way whichever stage refused.
 */
export const compareDocxParseError = (
  side: "base" | "target",
  cause: unknown,
): CompareDocxParseError => {
  const limit = inputLimitErrorIn(cause);
  return new CompareDocxParseError({
    message: `The ${side} document could not be parsed: ${
      limit === undefined ? innermostMessage(cause) : limit.message
    }`,
    side,
    refusal:
      limit === undefined
        ? { type: "unreadable" }
        : { type: "limit", error: limit },
    cause,
  });
};

/**
 * The applier refused at least one derived operation, so accepting the result
 * would not reproduce the target. Reported instead of returning a package that
 * silently under-represents the difference.
 */
export class CompareDocxApplyError extends CompareDocxApplyErrorBase<{
  message: string;
  skipped: readonly FolioAIEditSkippedOperation[];
}> {}

/**
 * The generated tracked changes do not accept back to the target. Raised by
 * the self-check {@link compareDocx} runs before returning: a redline that
 * quietly loses part of the difference is worse than no redline, so the
 * mismatch is surfaced instead of the document.
 */
export class CompareDocxRoundTripError extends CompareDocxRoundTripErrorBase<{
  message: string;
  story: FolioDocumentStoryHandle;
  /** The invariant that did not hold, and what diverged under it. */
  invariant: CompareVerificationInvariant;
  cause: CompareVerificationCause;
  /**
   * Every invariant that failed, not only the one named above: a redline that
   * loses a difference usually loses it in both directions, and a caller
   * deciding what to do next wants the whole list. Each detail is structural,
   * so it is safe to log or quote.
   */
  failures: readonly CompareVerificationFailure[];
}> {}

/** The difference needs more operations than the engine will generate. */
export class CompareDocxOperationLimitError extends CompareDocxOperationLimitErrorBase<{
  message: string;
  limit: number;
}> {}

const CompareDocxSerializeErrorBase: TaggedErrorClass<"CompareDocxSerializeError"> =
  TaggedError("CompareDocxSerializeError");

export class CompareDocxSerializeError extends CompareDocxSerializeErrorBase<{
  message: string;
  cause: unknown;
}> {}

/**
 * A serialize failure whose message names the reason.
 *
 * `cause` is structured context a caller can branch on, but a log line, a
 * report and the corpus census read the message, and a constant one collapses
 * every distinct save failure into a single undiagnosable row.
 */
export const compareDocxSerializeError = (
  context: string,
  cause: unknown,
): CompareDocxSerializeError =>
  new CompareDocxSerializeError({
    message: `${context}: ${cause instanceof Error ? cause.message : String(cause)}`,
    cause,
  });

/**
 * A container's final paragraph mark carries a revision, so the package would
 * not open, or would open carrying one no reader can resolve.
 *
 * A deleted paragraph mark means "merge this paragraph into the following
 * one", an inserted one means the break was added and rejecting it closes the
 * paragraph back over the next one, and a container's last paragraph has no
 * following one either way. Checked before the package is written, and fatal
 * under either `onUnverified` setting: there is no redline to emit when a
 * consumer refuses the file.
 */
export class CompareDocxFinalParagraphMarkError extends CompareDocxFinalParagraphMarkErrorBase<{
  message: string;
  /** Every container that carries one, each named structurally. */
  revisions: readonly FinalParagraphMarkRevision[];
}> {}

export type CompareDocxError =
  | CompareDocxApplyError
  | CompareDocxFinalParagraphMarkError
  | CompareDocxOperationLimitError
  | CompareDocxParseError
  | CompareDocxRoundTripError
  | CompareDocxSerializeError
  | InvalidCompareDocxOptionsError;
