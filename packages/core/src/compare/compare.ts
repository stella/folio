import { panic, Result } from "better-result";
import { Fragment, type Node as PMNode } from "prosemirror-model";

import {
  COMPARISON_STORY_CONTENT,
  type FolioDocumentStoryHandle,
  type FolioDocxReviewer,
  type FolioNumberingLevel,
  type FolioRevisionStamp,
  getFolioDocxComparisonAccess,
  openComparisonReviewer,
} from "../ai-edits/headless";
/**
 * Deterministic `.docx` compare: two packages in, one redlined package plus a
 * JSON change list out.
 *
 * ## Determinism contract
 *
 * `compareDocx(base, target, options)` is a pure function of its three
 * arguments. It reads no clock and no randomness: revision dates come from
 * `options.timestamp`, and revision ids from a seed derived from the base
 * document's own highest existing revision id, so two runs over the same
 * inputs produce byte-identical buffers and deeply equal change lists.
 *
 * ## Round-trip contract
 *
 * Accepting every tracked change in the result yields the target's content;
 * rejecting every one yields the base's. Both directions are checked before
 * the call returns, and the verdict travels with the result as
 * `verification`. Anything the comparison does not cover is reported in
 * `unsupported`, or fails the call, rather than being silently dropped.
 *
 * An unproven redline is refused by default. `onUnverified: "emit"` returns it
 * anyway, with every invariant that did not hold named: a caller that would
 * rather show its best attempt and say what is missing can, and one that wants
 * a redline it can stand behind still gets nothing else.
 *
 * ## Stages
 *
 * The call is four named steps: {@link parseComparison},
 * {@link planComparison}, {@link applyComparison}, {@link serializeComparison}.
 * `compareDocx` is their composition and nothing else, so the benchmark can
 * time the stages separately without keeping a second copy of the pipeline
 * that would drift from this one.
 *
 * @packageDocumentation
 */
import {
  type NoteReferenceLabels,
  noteReferenceOf,
  withComparisonNoteReferenceEdits,
} from "../ai-edits/note-references";
import {
  alignedNoteReferenceLabels,
  detachFolioAIEditSnapshotExternalHyperlinks,
  numberingReferenceKeysOf,
  relabelFolioAIEditSnapshotNoteReferences,
  sourceDocumentOf,
  storyTablesOf,
} from "../ai-edits/snapshot";
import { projectTableGeometry } from "../ai-edits/table-geometry";
import {
  type FolioTableTemplates,
  tableTemplateCanCrossPackageLosslessly,
} from "../ai-edits/table-template";
import type {
  FolioAIBlock,
  FolioAIEditAppliedOperation,
  FolioAIEditSkippedOperation,
  FolioAIEditSkipReason,
  FolioAIEditSnapshot,
} from "../ai-edits/types";
import {
  createScopedWordDiffOptions,
  type WordDiffGranularity,
} from "../ai-edits/word-diff";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { pairFolioDocumentStories } from "../document-stories";
import { isAltChunkMarkup } from "../docx/altChunk";
import {
  isOpaqueNestedRowMarkup,
  opaqueRevisionCarrierName,
} from "../docx/opaqueCarrier";
import { sectionReferenceHistory } from "../docx/sectionReferenceHistory";
import { sameCanonicalInlinePresentation } from "../internal/compare/inline-presentation";
import { revisionIdSeedAbove } from "../prosemirror/plugins/revisionIds";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import type { Document, SectionProperties } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import { createContentComparisonWorkSession } from "./content";
import {
  finalSectionAgrees,
  rendersAsAbsentReference,
  type SectionReferences,
  unionReferences,
} from "./headerFooterPresence";
import { importStyleClosureWithNumbering } from "./import-style-closure";
import { MISSING_NOTE_DETAIL, sameInlineAtoms } from "./inline-atoms";
import { describeInlineAtomRefusal } from "./inline-atoms-model";
import { authoredInlineProvenanceDifference } from "./inline-provenance";
import type { TargetStyleReferences } from "./inserted-paragraph-content";
import { alignNoteIdentities } from "./note-alignment";
import {
  type CompareStoryPlan,
  type CompareTableTemplateRequest,
  planStoryCompare,
} from "./plan";
import { withFixedPackageDates } from "./reproducible-package";
import { compareSectionBoundaryProperties } from "./section-boundary-properties";
import {
  type CompareChange,
  CompareDocxApplyError,
  type CompareDocxError,
  CompareDocxFinalParagraphMarkError,
  CompareDocxOperationLimitError,
  type CompareDocxOptions,
  type CompareDocxParseError,
  compareDocxParseError,
  CompareDocxRoundTripError,
  type CompareDocxSerializeError,
  compareDocxSerializeError,
  type CompareFolioRequirement,
  type CompareResult,
  type CompareUnsupportedPart,
  InvalidCompareDocxOptionsError,
} from "./types";
import {
  classifyGeometryMismatch,
  classifyProjectionMismatch,
  type CompareVerification,
  type CompareVerificationFailure,
  revisedFinalParagraphMarks,
} from "./verification";

/**
 * Cap on operations one comparison generates. Both inputs are untrusted
 * documents, and each operation costs a document walk plus revision ids.
 */
export const MAX_COMPARE_OPERATIONS = 10_000;

type ParseSideOptions = {
  side: "base" | "target";
  author: string;
  session: HeadlessReviewerSession | undefined;
};

const parseSide = async (
  buffer: ArrayBuffer,
  { side, author, session }: ParseSideOptions,
): Promise<Result<FolioDocxReviewer, CompareDocxParseError>> =>
  await Result.tryPromise({
    try: async () =>
      await openComparisonReviewer(buffer, {
        author,
        ...(session === undefined ? {} : { session }),
      }),
    catch: (cause) => compareDocxParseError(side, cause),
  });

const snapshotContainsUnsupportedCarrier = (
  snapshot: FolioAIEditSnapshot,
): boolean => {
  let found = false;
  sourceDocumentOf(snapshot).descendants((node) => {
    if (node.type.name === "preservedBlock") {
      const xml = node.attrs["xml"];
      if (
        typeof xml === "string" &&
        (isAltChunkMarkup(xml) ||
          opaqueRevisionCarrierName(xml) !== undefined ||
          isOpaqueNestedRowMarkup(xml))
      ) {
        found = true;
      }
    }
    const preserved = node.attrs["_preserved"];
    if (
      preserved !== null &&
      typeof preserved === "object" &&
      "children" in preserved
    ) {
      const children: unknown = preserved.children;
      if (!Array.isArray(children)) {
        return;
      }
      for (const child of children) {
        if (child === null || typeof child !== "object" || !("xml" in child)) {
          continue;
        }
        const xml = child.xml;
        if (
          typeof xml === "string" &&
          (opaqueRevisionCarrierName(xml) !== undefined ||
            isOpaqueNestedRowMarkup(xml))
        ) {
          found = true;
        }
      }
    }
  });
  return found;
};

type FormattingRoundTripFailureOptions = {
  invariant: CompareVerificationFailure["invariant"];
  story: FolioDocumentStoryHandle;
  changes: readonly CompareChange[];
  actualBlocks: readonly FolioAIBlock[];
  expectedBlocks: readonly FolioAIBlock[];
  expectedBlockId: (
    change: Extract<CompareChange, { kind: "format" }>,
  ) => string;
};

/** Verify formatting only where the plan claims a text-equal formatting change. */
const formattingRoundTripFailure = ({
  invariant,
  story,
  changes,
  actualBlocks,
  expectedBlocks,
  expectedBlockId,
}: FormattingRoundTripFailureOptions): CompareVerificationFailure | null => {
  const expectedIndexById = new Map(
    expectedBlocks.map(({ id }, index) => [id, index]),
  );
  const checkedExpectedIds = new Set<string>();
  for (const change of changes) {
    if (change.kind !== "format") {
      continue;
    }
    const expectedId = expectedBlockId(change);
    if (checkedExpectedIds.has(expectedId)) {
      continue;
    }
    checkedExpectedIds.add(expectedId);
    const expectedIndex = expectedIndexById.get(expectedId) ?? -1;
    const expected = expectedBlocks.at(expectedIndex);
    const actual = actualBlocks.at(expectedIndex);
    if (expectedIndex === -1 || !actual || !expected) {
      return {
        invariant,
        cause: "inline-formatting",
        story,
        detail:
          "a text-equal aligned block could not be projected for formatting verification",
      };
    }
    if (!sameCanonicalInlinePresentation(actual, expected)) {
      return {
        invariant,
        cause: "inline-formatting",
        story,
        detail:
          "supported inline formatting differs in a text-equal aligned block",
      };
    }
  }
  return null;
};

const numberingKey = ({
  numId,
  level,
}: Pick<FolioNumberingLevel, "numId" | "level">): string =>
  `${String(numId)}:${String(level)}`;

const sameNumbering = (
  left: FolioNumberingLevel,
  right: FolioNumberingLevel,
): boolean =>
  left.format === right.format &&
  left.levelText === right.levelText &&
  left.start === right.start;

/**
 * Referenced numbering levels that differ between the two packages, in
 * `numId` then level order.
 *
 * A list renumbered BY an edit needs no entry: labels come from these
 * definitions rather than from the paragraphs, so inserting an item already
 * renumbers the ones below it as-if-accepted. A definition that itself
 * changed — decimal to lower-roman, a different level template, a different
 * start — changes every label in the list and nothing in any block's text,
 * which is exactly the difference a caller would otherwise never hear about.
 */
type NumberingChange = Extract<CompareChange, { kind: "numbering" }>;

const compareNumbering = (
  base: FolioDocxReviewer,
  target: FolioDocxReviewer,
  referenced: ReadonlySet<string>,
): NumberingChange[] => {
  const baseLevels = new Map(
    base
      .readNumberingDefinitions()
      .map((level) => [numberingKey(level), level]),
  );
  const targetLevels = new Map(
    target
      .readNumberingDefinitions()
      .map((level) => [numberingKey(level), level]),
  );
  const changes: NumberingChange[] = [];
  for (const [key, before] of baseLevels) {
    if (!referenced.has(key)) {
      continue;
    }
    const after = targetLevels.get(key) ?? null;
    if (after === null || !sameNumbering(before, after)) {
      changes.push({
        kind: "numbering",
        numId: before.numId,
        level: before.level,
        before,
        after,
      });
    }
  }
  for (const [key, after] of targetLevels) {
    if (referenced.has(key) && !baseLevels.has(key)) {
      changes.push({
        kind: "numbering",
        numId: after.numId,
        level: after.level,
        before: null,
        after,
      });
    }
  }
  return changes.toSorted(
    (left, right) => left.numId - right.numId || left.level - right.level,
  );
};

/** Two stories the comparison will align against one another. */
export type ComparedStoryPair = {
  baseStory: FolioDocumentStoryHandle;
  targetStory: FolioDocumentStoryHandle;
  baseSnapshot: FolioAIEditSnapshot;
  /** Raw base expectation when Folio-exact staging added an untracked carrier. */
  rawBaseSnapshot?: FolioAIEditSnapshot;
  targetSnapshot: FolioAIEditSnapshot;
};

type FinalSectionComparison =
  | { status: "same"; references?: SectionReferences }
  | {
      status: "stage";
      previous: SectionProperties;
      target: SectionProperties;
      references?: SectionReferences;
    }
  | { status: "unsupported"; detail: string };

const withoutSectionChangeHistory = ({
  propertyChanges: _propertyChanges,
  ...properties
}: SectionProperties): SectionProperties => properties;

const sectionRelationshipMap = (
  pairs: readonly ComparedStoryPair[],
): ReadonlyMap<string, string> => {
  const mapped = new Map<string, string>();
  for (const { baseStory, targetStory } of pairs) {
    if (
      (baseStory.type !== "header" && baseStory.type !== "footer") ||
      (targetStory.type !== "header" && targetStory.type !== "footer") ||
      baseStory.type !== targetStory.type
    ) {
      continue;
    }
    mapped.set(targetStory.relationshipId, baseStory.relationshipId);
  }
  return mapped;
};

const remapSectionReferences = (
  references:
    | SectionProperties["headerReferences"]
    | SectionProperties["footerReferences"],
  relationshipIds: ReadonlyMap<string, string>,
) => {
  if (references === undefined) return undefined;
  const remapped = [];
  for (const reference of references) {
    const relationshipId = relationshipIds.get(reference.rId);
    if (relationshipId === undefined) return null;
    remapped.push({ ...reference, rId: relationshipId });
  }
  return remapped;
};

type ReferenceAdmission = Parameters<typeof unionReferences>[0]["admits"];

type WordSectionReferencesOptions = {
  current: SectionProperties;
  targetHeaders: SectionProperties["headerReferences"];
  targetFooters: SectionProperties["footerReferences"];
  admits: ReferenceAdmission | undefined;
};

/**
 * The references a Word-format section keeps on both views. A tracked
 * section change cannot record a reference, so they are the base's when the
 * sides agree; with `admits`, a reference only one side states joins them
 * where its empty counterpart renders as none (`headerFooterPresence.ts`).
 */
const wordSectionReferences = ({
  current,
  targetHeaders,
  targetFooters,
  admits,
}: WordSectionReferencesOptions): SectionReferences | null => {
  if (admits === undefined)
    return canonicalJson(targetHeaders) ===
      canonicalJson(current.headerReferences) &&
      canonicalJson(targetFooters) === canonicalJson(current.footerReferences)
      ? {
          headerReferences: current.headerReferences,
          footerReferences: current.footerReferences,
        }
      : null;
  const headerReferences = unionReferences({
    kind: "header",
    base: current.headerReferences,
    target: targetHeaders,
    admits,
  });
  const footerReferences = unionReferences({
    kind: "footer",
    base: current.footerReferences,
    target: targetFooters,
    admits,
  });
  return headerReferences === null || footerReferences === null
    ? null
    : { headerReferences, footerReferences };
};

type StagedSectionProperties = {
  previous: SectionProperties;
  target: SectionProperties;
  /** References to name before staging, where they differ from the base's. */
  references?: SectionReferences;
};

const withReferences = (
  properties: SectionProperties,
  { headerReferences, footerReferences }: SectionReferences,
): SectionProperties => {
  const {
    headerReferences: _headers,
    footerReferences: _footers,
    ...rest
  } = properties;
  return {
    ...rest,
    ...(headerReferences !== undefined && { headerReferences }),
    ...(footerReferences !== undefined && { footerReferences }),
  };
};

const safelyStageSectionProperties = ({
  current,
  target,
  relationshipIds,
  revisionFormat,
  admits,
}: {
  current: SectionProperties;
  target: SectionProperties;
  relationshipIds: ReadonlyMap<string, string>;
  revisionFormat: "word" | "folio-exact";
  admits?: ReferenceAdmission;
}): StagedSectionProperties | null => {
  const targetHeaders = remapSectionReferences(
    target.headerReferences,
    relationshipIds,
  );
  const targetFooters = remapSectionReferences(
    target.footerReferences,
    relationshipIds,
  );
  if (
    targetHeaders === null ||
    targetFooters === null ||
    target.printerSettingsRelationshipId !==
      current.printerSettingsRelationshipId
  ) {
    return null;
  }
  const kept =
    revisionFormat === "word"
      ? wordSectionReferences({ current, targetHeaders, targetFooters, admits })
      : { headerReferences: targetHeaders, footerReferences: targetFooters };
  if (kept === null) return null;
  const safeTarget = withReferences(
    {
      ...withoutSectionChangeHistory(target),
      ...(current.printerSettingsRelationshipId !== undefined && {
        printerSettingsRelationshipId: current.printerSettingsRelationshipId,
      }),
    },
    kept,
  );
  if (revisionFormat !== "word")
    return {
      previous: withoutSectionChangeHistory(current),
      target: safeTarget,
    };
  const previous = withReferences(withoutSectionChangeHistory(current), kept);
  const named =
    canonicalJson(kept.headerReferences) !==
      canonicalJson(current.headerReferences) ||
    canonicalJson(kept.footerReferences) !==
      canonicalJson(current.footerReferences);
  return named
    ? { previous, target: safeTarget, references: kept }
    : { previous, target: safeTarget };
};

type AcceptedFinalSectionOptions = {
  base: SectionProperties | undefined;
  target: SectionProperties;
  relationshipIds: ReadonlyMap<string, string>;
};

/**
 * The target's final section in the base package's names, which accepting
 * every change must reproduce; `null` where a reference names a part the
 * comparison did not pair. The base's printer settings stay, as staging keeps
 * them.
 */
const acceptedFinalSection = ({
  base,
  target,
  relationshipIds,
}: AcceptedFinalSectionOptions): SectionProperties | null => {
  const headerReferences = remapSectionReferences(
    target.headerReferences,
    relationshipIds,
  );
  const footerReferences = remapSectionReferences(
    target.footerReferences,
    relationshipIds,
  );
  if (headerReferences === null || footerReferences === null) return null;
  const { printerSettingsRelationshipId: _printerSettings, ...properties } =
    withoutSectionChangeHistory(target);
  return withReferences(
    {
      ...properties,
      ...(base?.printerSettingsRelationshipId !== undefined && {
        printerSettingsRelationshipId: base.printerSettingsRelationshipId,
      }),
    },
    { headerReferences, footerReferences },
  );
};

const stageInsertedSectionProperties = ({
  target,
  relationshipIds,
}: {
  target: SectionProperties;
  relationshipIds: ReadonlyMap<string, string>;
}): SectionProperties | null => {
  if (target.printerSettingsRelationshipId !== undefined) return null;
  const headers = remapSectionReferences(
    target.headerReferences,
    relationshipIds,
  );
  const footers = remapSectionReferences(
    target.footerReferences,
    relationshipIds,
  );
  if (headers === null || footers === null) return null;
  return {
    ...withoutSectionChangeHistory(target),
    ...(headers !== undefined && { headerReferences: headers }),
    ...(footers !== undefined && { footerReferences: footers }),
  };
};

type FinalSectionComparisonOptions = {
  base: SectionProperties | undefined;
  target: SectionProperties | undefined;
  /** The packages compared, each holding the empty stories made for the other's parts. */
  baseDocument: Document;
  targetDocument: Document;
  pairs: readonly ComparedStoryPair[];
  revisionFormat: "word" | "folio-exact";
};

const compareFinalSectionProperties = ({
  base,
  target,
  baseDocument,
  targetDocument,
  pairs,
  revisionFormat,
}: FinalSectionComparisonOptions): FinalSectionComparison => {
  if (base === undefined && target === undefined) return { status: "same" };
  // A body without final section properties and one whose `w:sectPr` states
  // none are the same section: every property takes its default either way.
  // So a side without one compares as an empty one, which a section change
  // can record and resolve.
  const comparedBase = base ?? {};
  const comparedTarget = target ?? {};
  if (
    comparedBase.propertyChanges !== undefined ||
    comparedTarget.propertyChanges !== undefined
  ) {
    return {
      status: "unsupported",
      detail: "input final section already carries tracked changes",
    };
  }
  const relationshipIds = sectionRelationshipMap(pairs);
  const targetRelationshipOf = new Map(
    [...relationshipIds].map(([targetId, baseId]) => [baseId, targetId]),
  );
  // A reference only one side states names a story the comparison compared
  // against an empty one on the other side; that side keeps the reference
  // only where the empty story renders as none. The result carries the
  // base's styles on both views, so the story is laid out in them.
  const admits: ReferenceAdmission = ({ side, slot, relationshipId }) => {
    const absent =
      side === "base"
        ? {
            document: targetDocument,
            section: comparedTarget,
            relationshipId: targetRelationshipOf.get(relationshipId),
          }
        : { document: baseDocument, section: comparedBase, relationshipId };
    return (
      absent.relationshipId !== undefined &&
      rendersAsAbsentReference({
        document: absent.document,
        section: absent.section,
        slot,
        relationshipId: absent.relationshipId,
        styles: baseDocument,
      })
    );
  };
  const staged = safelyStageSectionProperties({
    current: comparedBase,
    target: comparedTarget,
    relationshipIds,
    revisionFormat,
    admits,
  });
  if (!staged)
    return {
      status: "unsupported",
      detail: "final section relationship references differ",
    };
  const references =
    staged.references === undefined ? {} : { references: staged.references };
  return canonicalJson(staged.previous) === canonicalJson(staged.target)
    ? { status: "same", ...references }
    : {
        status: "stage",
        previous: staged.previous,
        target: staged.target,
        ...references,
      };
};

/** Everything the later stages need, and nothing they have to re-derive. */
export type ParsedComparison = {
  /** Token size a changed paragraph's redline is cut at. */
  granularity: WordDiffGranularity;
  revisionFormat: "word" | "folio-exact";
  terminalTableCarrierStaged: boolean;
  /**
   * The base package as it arrived. It is the result when nothing changed, but
   * only when it carried no revisions of its own: otherwise the compared base
   * is its accepted view and these bytes are a different document.
   */
  baseBuffer: ArrayBuffer;
  baseCarriedRevisions: boolean;
  reviewer: FolioDocxReviewer;
  /** The target side, which the inline matchers read the target story from. */
  targetReviewer: FolioDocxReviewer;
  revisionStamp: FolioRevisionStamp;
  packageDate: Date;
  pairs: readonly ComparedStoryPair[];
  /** Package-level numbering differences, which belong to no story. */
  numberingChanges: readonly CompareChange[];
  numberingStage: ReturnType<
    typeof importStyleClosureWithNumbering
  >["numberingStage"];
  finalSectionComparison: FinalSectionComparison;
  styleImportFailure: string | undefined;
  /** How the imported revision styles are named in the base package. */
  targetStyleReferences: TargetStyleReferences | undefined;
  unsupported: readonly CompareUnsupportedPart[];
};

/** Stage 1: both packages to editor models, paired story by story. */
export const parseComparison = async (
  base: ArrayBuffer,
  target: ArrayBuffer,
  options: CompareDocxOptions,
): Promise<
  Result<
    ParsedComparison,
    CompareDocxParseError | InvalidCompareDocxOptionsError
  >
> => {
  const revisionFormat = options.revisionFormat ?? "word";
  if (revisionFormat !== "word" && revisionFormat !== "folio-exact") {
    return Result.err(
      new InvalidCompareDocxOptionsError({
        message: "revisionFormat must be word or folio-exact.",
        option: "revisionFormat",
        receivedValue: revisionFormat,
      }),
    );
  }
  const packageDate = new Date(options.timestamp);
  if (Number.isNaN(packageDate.getTime())) {
    return Result.err(
      new InvalidCompareDocxOptionsError({
        message: "timestamp must be a date the package can be stamped with.",
        option: "timestamp",
        receivedValue: options.timestamp,
      }),
    );
  }

  // Notes pair by the notes they are, not by package-local ids a save renumbers.
  // The first read of either package, through the bounded reader the parse
  // uses: a package past one of its bounds is refused here, before any work.
  const aligned = await alignNoteIdentities(base, target);
  if (aligned.isErr()) {
    return Result.err(aligned.error);
  }
  const notesAligned = aligned.value;
  const baseParse = await parseSide(notesAligned.base, {
    side: "base",
    author: options.author,
    session: options.session,
  });
  if (baseParse.isErr()) {
    return Result.err(baseParse.error);
  }
  const targetParse = await parseSide(notesAligned.target, {
    side: "target",
    author: options.author,
    session: options.session,
  });
  if (targetParse.isErr()) {
    return Result.err(targetParse.error);
  }

  const reviewer = baseParse.value;
  const targetReviewer = targetParse.value;
  // Compare the accepted view of both sides. An input that already carries
  // revisions otherwise makes the result unreadable: the redline would layer
  // this comparison's marks on top of someone else's, and rejecting them all
  // would land on neither document. Accepting first states one question --
  // how does the base as it stands differ from the target as it stands --
  // and leaves the answer as the only redline in the package.
  //
  // EVERY story, not only the paired ones. A note or a header the other side
  // does not have is reported rather than compared, but the base's copy of it
  // still ships in the result, so it ships accepted like the rest -- and an
  // unresolvable mark it carried, on the paragraph a note ends with, would
  // otherwise fail the structural guard on bytes this comparison never wrote.
  const baseProjection = getFolioDocxComparisonAccess(reviewer).projectStories(
    "with-revision-census",
  );
  const targetProjection = getFolioDocxComparisonAccess(
    targetReviewer,
  ).projectStories("without-revision-census");
  const baseStories: FolioDocumentStoryHandle[] = [];
  const targetStories: FolioDocumentStoryHandle[] = [];
  const baseSnapshots = new Map<
    FolioDocumentStoryHandle,
    FolioAIEditSnapshot | null
  >();
  const targetSnapshots = new Map<
    FolioDocumentStoryHandle,
    FolioAIEditSnapshot | null
  >();
  for (const { handle, snapshot } of baseProjection.stories) {
    baseStories.push(handle);
    baseSnapshots.set(handle, snapshot);
  }
  for (const { handle, snapshot } of targetProjection.stories) {
    targetStories.push(handle);
    targetSnapshots.set(handle, snapshot);
  }
  const pairs: ComparedStoryPair[] = [];
  const importedHeaderFooterTargetSnapshots = new Set<FolioAIEditSnapshot>();
  const unsupported: CompareUnsupportedPart[] = [];
  const referencedNumberingLevels = new Set<string>();
  let terminalTableCarrierStaged = false;
  const collectNumberingReferences = (
    snapshot: FolioAIEditSnapshot | null | undefined,
  ): void => {
    if (!snapshot) {
      return;
    }
    for (const referenceKey of numberingReferenceKeysOf(snapshot)) {
      referencedNumberingLevels.add(referenceKey);
    }
  };

  for (const storyPair of pairFolioDocumentStories(
    baseStories,
    targetStories,
  )) {
    let { baseStory, revisedStory: targetStory } = storyPair;
    let targetHeaderFooterWasImported = false;
    let targetHeaderFooterNeedsExternalHyperlinkRebinding = false;
    // A missing part is compared against an empty editable story. Section
    // selection still has its own verifier: importing a part does not prove
    // that adding or removing its reference is representable as a revision.
    if (
      !baseStory &&
      targetStory &&
      (targetStory.type === "header" || targetStory.type === "footer")
    ) {
      baseStory = await getFolioDocxComparisonAccess(
        reviewer,
      ).createComparisonHeaderFooter({
        source: targetReviewer,
        story: targetStory,
        receives: COMPARISON_STORY_CONTENT.SOURCE,
      });
      if (baseStory) {
        targetHeaderFooterWasImported = true;
        targetHeaderFooterNeedsExternalHyperlinkRebinding = true;
        baseSnapshots.set(baseStory, reviewer.snapshotStory(baseStory));
      }
    }
    if (
      !targetStory &&
      baseStory &&
      revisionFormat === "folio-exact" &&
      (baseStory.type === "header" || baseStory.type === "footer")
    ) {
      // The section revision retains the old part through its prior references.
      // Its content is unchanged; the reference selection owns its removal.
      continue;
    }
    if (
      !targetStory &&
      baseStory &&
      (baseStory.type === "header" || baseStory.type === "footer")
    ) {
      targetStory = await getFolioDocxComparisonAccess(
        targetReviewer,
      ).createComparisonHeaderFooter({
        source: reviewer,
        story: baseStory,
        // The base's content is tracked as removed; none of it crosses.
        receives: COMPARISON_STORY_CONTENT.NONE,
      });
      if (targetStory) {
        targetHeaderFooterNeedsExternalHyperlinkRebinding = true;
        targetSnapshots.set(
          targetStory,
          targetReviewer.snapshotStory(targetStory),
        );
      }
    }
    if (!baseStory) {
      if (!targetStory) {
        panic("A story pair contained neither a base nor a target story");
      }
      collectNumberingReferences(targetSnapshots.get(targetStory));
      unsupported.push({
        reason: "story-missing-in-base",
        baseStory: null,
        targetStory,
      });
      continue;
    }
    if (!targetStory) {
      collectNumberingReferences(baseSnapshots.get(baseStory));
      unsupported.push({
        reason: "story-missing-in-target",
        baseStory,
        targetStory: null,
      });
      continue;
    }
    let baseSnapshot = baseSnapshots.get(baseStory);
    let targetSnapshot = targetSnapshots.get(targetStory);
    collectNumberingReferences(baseSnapshot);
    collectNumberingReferences(targetSnapshot);
    if (!baseSnapshot || !targetSnapshot) {
      unsupported.push({
        reason: "story-not-editable",
        baseStory,
        targetStory,
      });
      continue;
    }
    if (
      snapshotContainsUnsupportedCarrier(baseSnapshot) ||
      snapshotContainsUnsupportedCarrier(targetSnapshot)
    ) {
      unsupported.push({
        reason: "unsupported-content",
        baseStory,
        targetStory,
      });
      continue;
    }
    const rawBaseSnapshot = baseSnapshot;
    if (
      revisionFormat === "folio-exact" &&
      baseStory.type === "main" &&
      getFolioDocxComparisonAccess(reviewer).stageTerminalTableReviewCarrier(
        sourceDocumentOf(targetSnapshot),
      )
    ) {
      const staged = reviewer.snapshotStory(baseStory);
      if (!staged) {
        panic("A staged terminal-table carrier lost the main story snapshot");
      }
      baseSnapshot = staged;
      baseSnapshots.set(baseStory, staged);
      terminalTableCarrierStaged = true;
    }
    if (targetHeaderFooterNeedsExternalHyperlinkRebinding) {
      const detached =
        detachFolioAIEditSnapshotExternalHyperlinks(targetSnapshot);
      if (!detached) {
        unsupported.push({
          reason: "story-not-editable",
          baseStory,
          targetStory,
        });
        continue;
      }
      targetSnapshot = detached;
      targetSnapshots.set(targetStory, targetSnapshot);
    }
    if (targetHeaderFooterWasImported)
      importedHeaderFooterTargetSnapshots.add(targetSnapshot);
    pairs.push({
      baseStory,
      targetStory,
      baseSnapshot,
      ...(terminalTableCarrierStaged &&
        rawBaseSnapshot !== baseSnapshot && { rawBaseSnapshot }),
      targetSnapshot,
    });
  }

  const targetNumIds = new Set(
    getFolioDocxComparisonAccess(targetReviewer)
      .numberingDefinitions()
      ?.nums.map(({ numId }) => numId) ?? [],
  );
  const targetNumberingReferences = pairs.flatMap(({ targetSnapshot }) =>
    targetSnapshot.blocks.flatMap((block) => {
      switch (block.kind) {
        case "diagnostic":
          return [];
        case "paragraph":
        case "heading":
        case "listItem": {
          // A paragraph that states a defined list but shows no label (one
          // that holds only its section mark) still names that list in the
          // destination, so the list is imported and its numId remapped.
          const stated =
            block.statedNumbering.kind === "reference" &&
            targetNumIds.has(block.statedNumbering.numId)
              ? [
                  {
                    numId: block.statedNumbering.numId,
                    level: block.statedNumbering.ilvl ?? 0,
                  },
                ]
              : [];
          return block.listReference
            ? [block.listReference, ...stated]
            : stated;
        }
        default: {
          const unreachable: never = block;
          return panic("Unhandled comparison block kind", {
            block: unreachable,
          });
        }
      }
    }),
  );
  const numberingChanges = compareNumbering(
    reviewer,
    targetReviewer,
    referencedNumberingLevels,
  );
  const resources = importStyleClosureWithNumbering({
    destination: reviewer,
    source: targetReviewer,
    snapshots: pairs.map(({ targetSnapshot }) => targetSnapshot),
    importedHeaderFooterSnapshots: [...importedHeaderFooterTargetSnapshots],
    numberingReferences: targetNumberingReferences,
  });
  const { styleImport, numberingStage } = resources;
  const comparisonPairs = pairs.map(
    ({ baseStory, targetStory, baseSnapshot, rawBaseSnapshot }, index) => ({
      baseStory,
      targetStory,
      baseSnapshot,
      rawBaseSnapshot: rawBaseSnapshot ?? baseSnapshot,
      targetSnapshot:
        resources.snapshots.at(index) ??
        panic("A comparison resource import lost its snapshot"),
    }),
  );

  const finalSectionComparison = compareFinalSectionProperties({
    base: getFolioDocxComparisonAccess(reviewer).finalSectionProperties(),
    target:
      getFolioDocxComparisonAccess(targetReviewer).finalSectionProperties(),
    baseDocument: reviewer.toDocument(),
    targetDocument: targetReviewer.toDocument(),
    pairs: comparisonPairs,
    revisionFormat,
  });

  return Result.ok({
    granularity: options.granularity ?? "word",
    revisionFormat,
    terminalTableCarrierStaged,
    baseBuffer: notesAligned.base,
    baseCarriedRevisions: baseProjection.revisions.present,
    reviewer,
    targetReviewer,
    revisionStamp: {
      date: options.timestamp,
      idSeed: revisionIdSeedAbove(baseProjection.revisions.ids),
    },
    packageDate,
    pairs: comparisonPairs,
    numberingChanges,
    numberingStage,
    finalSectionComparison,
    styleImportFailure:
      styleImport.status === "unalignable" ? styleImport.detail : undefined,
    targetStyleReferences:
      styleImport.status === "unalignable"
        ? undefined
        : {
            styleIdMap: styleImport.styleIdMap,
            ...(styleImport.clearedStyleIds !== undefined && {
              clearedStyleIds: styleImport.clearedStyleIds,
            }),
          },
    unsupported,
  });
};

/** The note-reference markers a story's plan is written in: the base's, then the target's new notes. */
const noteReferenceLabelsOf = (pair: ComparedStoryPair) =>
  alignedNoteReferenceLabels(
    sourceDocumentOf(pair.baseSnapshot),
    sourceDocumentOf(pair.targetSnapshot),
  );

/** One story's plan, kept with the pair it belongs to. */
export type PlannedStoryComparison = {
  pair: ComparedStoryPair;
  plan: CompareStoryPlan;
};

const planCopiesNonPortableWholeTable = (
  pair: ComparedStoryPair,
  plan: CompareStoryPlan,
): boolean => {
  const targetTables = new Map(
    storyTablesOf(pair.targetSnapshot).map(
      ({ index, node }) => [index, node] as const,
    ),
  );
  return plan.tableTemplates.some(({ targetRowIndex, targetTableIndex }) => {
    if (targetRowIndex !== undefined) {
      return false;
    }
    const table = targetTables.get(targetTableIndex);
    return (
      table === undefined || !tableTemplateCanCrossPackageLosslessly(table)
    );
  });
};

/**
 * Stage 2: align every paired story and derive its operations. Pure — no
 * parsing, no serialization, no clock.
 */
export const planComparison = ({
  pairs,
}: ParsedComparison): Result<
  readonly PlannedStoryComparison[],
  CompareDocxOperationLimitError
> => {
  const planned: PlannedStoryComparison[] = [];
  const workSession = createContentComparisonWorkSession();
  let remainingOperations = MAX_COMPARE_OPERATIONS;
  for (const pair of pairs) {
    const remainingLcsCells = workSession.alignment.remainingLcsCells;
    const remainingStructuralTokenLookups =
      workSession.alignment.remainingStructuralTokenLookups;
    const remainingMoveComparisons = workSession.remainingMoveComparisons;
    const remainingMoveTokenLookups = workSession.remainingMoveTokenLookups;
    // Planned against the base's note-reference markers, so a reference both
    // sides keep reads the same on both even when the revised story numbers
    // its notes differently, and one the plan brings writes the base's marker.
    const planningTarget = relabelFolioAIEditSnapshotNoteReferences(
      pair.targetSnapshot,
      noteReferenceLabelsOf(pair),
    );
    let plan = planStoryCompare({
      story: pair.baseStory,
      baseSnapshot: pair.baseSnapshot,
      targetSnapshot: planningTarget,
      maxOperations: remainingOperations,
      wholeTableReplacement: "allow",
      workSession,
    });
    if (plan && planCopiesNonPortableWholeTable(pair, plan)) {
      // The first plan was speculative. Re-run the chosen fallback against
      // the same package-wide comparison allowance rather than charging both.
      workSession.alignment.remainingLcsCells = remainingLcsCells;
      workSession.alignment.remainingStructuralTokenLookups =
        remainingStructuralTokenLookups;
      workSession.remainingMoveComparisons = remainingMoveComparisons;
      workSession.remainingMoveTokenLookups = remainingMoveTokenLookups;
      plan = planStoryCompare({
        story: pair.baseStory,
        baseSnapshot: pair.baseSnapshot,
        targetSnapshot: planningTarget,
        maxOperations: remainingOperations,
        wholeTableReplacement: "avoid",
        workSession,
      });
    }
    if (plan === null) {
      return Result.err(
        new CompareDocxOperationLimitError({
          message:
            "The comparison needs more operations than the engine generates.",
          limit: MAX_COMPARE_OPERATIONS,
        }),
      );
    }
    planned.push({ pair, plan });
    remainingOperations -= plan.operations.length;
  }
  return Result.ok(planned);
};

/**
 * What a skipped operation says about the plan that derived it.
 *
 * Two different things go wrong at apply time, and only one of them leaves the
 * result unusable. A reason that says the plan did not match the document it
 * was planned against is an engine defect — the operations came from this very
 * snapshot moments earlier, so nothing should have moved under them, and a
 * redline built on the rest is built on a document the plan no longer
 * describes. A reason that says the applier had nothing to write, or could not
 * write that shape THERE, leaves the redline standing and turns the question
 * into "was anything lost", which is what the round-trip check answers a few
 * lines below. Refusing on those instead trades a partial answer for none, and
 * refuses a whole document because one paragraph sits inside a structure the
 * block snapshot does not model — a text box, a content control — where a
 * paragraph mark has nowhere to go.
 */
const COMPARE_SKIP_DISPOSITION = {
  missingBlock: "fatal",
  changedBlock: "fatal",
  ambiguousFind: "fatal",
  missingFind: "fatal",
  unsupportedBlock: "unwritable",
  unsupportedMode: "fatal",
  atomicBatchRejected: "fatal",
  preconditionFailed: "fatal",
  staleRange: "fatal",
  emptyOperation: "unwritable",
  pendingParagraphPropertyChange: "unwritable",
  pendingParagraphMarkDeletion: "unwritable",
  pendingParagraphMarkInsertion: "unwritable",
  pendingTableInsertion: "unwritable",
  pendingTableChange: "unwritable",
  existingRevisionConflict: "unwritable",
  pendingRunPropertyChange: "unwritable",
  noopOperation: "unwritable",
  documentVersionMismatch: "fatal",
  documentNotEditable: "fatal",
  payloadDoesNotFit: "unwritable",
  overlappingOperation: "fatal",
  splitsCharacter: "unwritable",
  protectedReference: "unwritable",
  missingStyle: "fatal",
  missingNumbering: "fatal",
  invalidResult: "fatal",
  pendingDeletion: "unwritable",
  // A comparison's session is not held to the locks
  // (`CANONICAL_ADMISSION.comparison`), so a lock refusal here is a defect.
  contentControlLock: "fatal",
} as const satisfies Record<FolioAIEditSkipReason, "fatal" | "unwritable">;

export const getCompareSkipDisposition = (
  reason: FolioAIEditSkipReason,
): "fatal" | "unwritable" => COMPARE_SKIP_DISPOSITION[reason];

/** What stage 3 produced: the change list, whether it was proven, and whether it wrote anything. */
export type AppliedComparison = {
  compatibility: import("./types").CompareCompatibility;
  changes: readonly CompareChange[];
  verification: CompareVerification;
  /** Every derived operation the applier wrote, story by story. */
  applied: readonly FolioAIEditAppliedOperation[];
  /** Derived operations the applier passed over without refusing the result. */
  skipped: readonly FolioAIEditSkippedOperation[];
  /**
   * Whether the stage wrote into the base document at all. A comparison that
   * found nothing writes nothing, and the serialize stage then hands the
   * arriving bytes back rather than reproducing them.
   */
  documentChanged: boolean;
};

/**
 * The table each `insertTable` / `insertTableRow` in the plan should place,
 * resolved against the target document the plan named it in.
 *
 * The plan is pure and names a table by index; the node lives in the other
 * package, which only this stage holds. A request naming a table the target
 * does not have resolves to nothing and the operation falls back to its cell
 * texts, which is the same redline the comparison produced before.
 */
const resolveTableTemplates = (
  targetTables: ReadonlyMap<number, PMNode>,
  requests: readonly CompareTableTemplateRequest[],
  noteReferenceLabels: NoteReferenceLabels,
): FolioTableTemplates => {
  const templates = new Map<string, PMNode>();
  for (const { operationId, targetTableIndex, targetRowIndex } of requests) {
    const table = targetTables.get(targetTableIndex);
    if (!table) {
      continue;
    }
    if (targetRowIndex === undefined) {
      templates.set(operationId, table);
      continue;
    }
    const row = table.maybeChild(targetRowIndex);
    if (row) {
      templates.set(
        operationId,
        withNoteReferenceMarkers(row, noteReferenceLabels),
      );
    }
  }
  return templates;
};

/**
 * The row with each note reference read as the marker the plan writes for
 * it (`[^2]`). A copied row cannot carry the other package's note reference,
 * so the copy keeps the reference's text only; as a marker, that text is what
 * the inline atom pass restores to a reference of the base's note, exactly as
 * it does for a paragraph the comparison inserts. Left as the reference's own
 * text, a digit, it read as body text and the note's reference was lost.
 */
const withNoteReferenceMarkers = (
  node: PMNode,
  labels: NoteReferenceLabels,
): PMNode => {
  if (node.isText) {
    const reference = noteReferenceOf(node);
    const marker = reference === null ? undefined : labels.labelOf(reference);
    return marker === undefined
      ? node
      : node.type.schema.text(marker, node.marks);
  }
  if (node.isLeaf) return node;
  let changed = false;
  const children: PMNode[] = [];
  node.forEach((child) => {
    const next = withNoteReferenceMarkers(child, labels);
    changed ||= next !== child;
    children.push(next);
  });
  return changed ? node.copy(Fragment.fromArray(children)) : node;
};

/**
 * Stage 3: write the planned operations into the base document as tracked
 * changes, then check the work rather than trust it. Both directions of the
 * round trip are checked, structure and table geometry included: accepting the
 * story's generated revisions must reproduce the target, and rejecting them
 * must reproduce the base it was compared from. A difference the operation
 * vocabulary cannot express would otherwise leave a redline that reads
 * plausibly and is wrong.
 *
 * The check reports rather than throws. {@link compareDocx} decides what to do
 * with an unverified result, because "give me your best attempt and tell me
 * what you could not represent" and "give me nothing unless you can prove it"
 * are both legitimate asks and only the caller knows which one it is making.
 */
export const applyComparison = (
  {
    reviewer,
    targetReviewer,
    revisionStamp,
    granularity,
    revisionFormat,
    terminalTableCarrierStaged,
    numberingChanges,
    numberingStage,
    finalSectionComparison,
    styleImportFailure,
    targetStyleReferences,
    pairs,
    unsupported,
  }: ParsedComparison,
  planned: readonly PlannedStoryComparison[],
): Result<
  AppliedComparison,
  CompareDocxApplyError | CompareDocxOperationLimitError
> => {
  const relationshipIds = sectionRelationshipMap(pairs);
  // Every note the base package defines: the paired ones and those only it has.
  const baseNotes = new Set<string>();
  for (const { baseStory } of [...pairs, ...unsupported]) {
    if (baseStory?.type === "footnote" || baseStory?.type === "endnote") {
      baseNotes.add(`${baseStory.type}:${String(baseStory.noteId)}`);
    }
  }
  const plannedOperationCount = planned.reduce(
    (count, { plan }) => count + plan.operations.length,
    0,
  );
  const finalSectionReferences =
    finalSectionComparison.status === "unsupported"
      ? undefined
      : finalSectionComparison.references;
  const finalSectionOperationCount =
    (finalSectionComparison.status === "stage" ? 1 : 0) +
    (finalSectionReferences === undefined ? 0 : 1);
  if (
    plannedOperationCount + finalSectionOperationCount >
    MAX_COMPARE_OPERATIONS
  ) {
    return Result.err(
      new CompareDocxOperationLimitError({
        message:
          "The comparison needs more operations than the engine generates.",
        limit: MAX_COMPARE_OPERATIONS,
      }),
    );
  }
  const comparisonAccess = getFolioDocxComparisonAccess(reviewer);
  const changes: CompareChange[] = [...numberingChanges];
  const failures: CompareVerificationFailure[] = [];
  const appliedOperations: FolioAIEditAppliedOperation[] = [];
  const skippedOperations: FolioAIEditSkippedOperation[] = [];
  if (styleImportFailure !== undefined)
    failures.push({
      invariant: "accept-reproduces-target",
      cause: "style",
      story: { type: "main" },
      detail: styleImportFailure,
    });
  // What each resolved view's final section must reproduce, read before any
  // change is staged.
  const baseFinalSection = comparisonAccess.finalSectionProperties();
  const targetFinalSection =
    getFolioDocxComparisonAccess(targetReviewer).finalSectionProperties();
  // The references both views keep go first: the tracked section change
  // records the rest of the section against them.
  const finalSectionReferencesNamed =
    finalSectionReferences !== undefined &&
    comparisonAccess.writeFinalSectionReferences(finalSectionReferences);
  const finalSectionChanged =
    finalSectionComparison.status === "stage" &&
    comparisonAccess.stageFinalSectionProperties({
      target: finalSectionComparison.target,
      previous: finalSectionComparison.previous,
      revision: revisionStamp,
    });
  if (finalSectionChanged) {
    changes.push({
      kind: "section-properties",
      location: { story: { type: "main" } },
    });
  }
  if (finalSectionComparison.status === "unsupported") {
    failures.push({
      invariant: "accept-reproduces-target",
      cause: "section-properties",
      story: { type: "main" },
      detail: finalSectionComparison.detail,
    });
  }
  let idSeed = revisionStamp.idSeed + (finalSectionChanged ? 1 : 0);
  if (numberingStage === "conflict") {
    failures.push({
      invariant: "accept-reproduces-target",
      cause: "list-level",
      story: { type: "main" },
      detail:
        "target numbering definitions cannot be imported without changing existing references",
    });
  }
  // Each story gets the range that starts where the previous story's ended.
  // A revision `w:id` is scoped to the package, not the part, so two stories
  // seeded alike would let a reader resolving a header revision resolve a
  // body revision with it.
  const folioRequirements = new Set<CompareFolioRequirement>();
  if (
    finalSectionChanged &&
    finalSectionComparison.status === "stage" &&
    sectionReferenceHistory(finalSectionComparison) !== undefined
  ) {
    folioRequirements.add("section-reference-history");
  }
  if (terminalTableCarrierStaged) {
    folioRequirements.add("terminal-table-carrier");
  }
  let documentChanged =
    numberingStage === "staged" ||
    finalSectionChanged ||
    finalSectionReferencesNamed;
  let remainingProvenanceRanges =
    MAX_COMPARE_OPERATIONS - plannedOperationCount - finalSectionOperationCount;
  const wordDiff = createScopedWordDiffOptions({ granularity });
  const edited: {
    pair: PlannedStoryComparison["pair"];
    plan: PlannedStoryComparison["plan"];
    rawBaseSnapshot: FolioAIEditSnapshot;
    baseBeforeGeometry: ReturnType<typeof projectTableGeometry>;
  }[] = [];
  for (const { pair, plan } of planned) {
    changes.push(...plan.changes);
    failures.push(...plan.verificationFailures);
    // Retained before anything lands: this is the document the redline is
    // written against, and rejecting every revision has to return to it.
    const rawBaseSnapshot = pair.rawBaseSnapshot ?? pair.baseSnapshot;
    const baseBeforeGeometry = projectTableGeometry(
      storyTablesOf(rawBaseSnapshot),
    );
    const targetTables = new Map(
      storyTablesOf(pair.targetSnapshot).map(
        ({ index, node }) => [index, node] as const,
      ),
    );

    // Table properties first, while the base's table indices still describe
    // the document the plan was written against: the operations below add and
    // remove tables, and every index past the first one would then name a
    // different table.
    const afterGeometry = reviewer.matchStoryTableGeometry({
      story: pair.baseStory,
      targetTables,
      pairings: plan.tableGeometryPairings,
      revisionStamp: { date: revisionStamp.date, idSeed },
    });
    const geometryChanged = afterGeometry > idSeed;
    documentChanged ||= geometryChanged;
    idSeed = afterGeometry;

    if (plan.operations.length > 0) {
      // The revised document adds and removes note references, which the
      // applier otherwise refuses to let a text edit do.
      const operationRevisionStamp = { date: revisionStamp.date, idSeed };
      const { applied, skipped, nextRevisionId } =
        withComparisonNoteReferenceEdits(() =>
          reviewer.applyDocumentOperationsToStory({
            story: pair.baseStory,
            snapshot: pair.baseSnapshot,
            revisionStamp: operationRevisionStamp,
            wordDiff,
            batch: {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              mode: "tracked-changes",
              operations: plan.operations,
            },
            tableTemplates: resolveTableTemplates(
              targetTables,
              plan.tableTemplates,
              noteReferenceLabelsOf(pair),
            ),
            ...(plan.cellInsertions.length > 0 && {
              cellInsertions: new Set(plan.cellInsertions),
            }),
            // The comparison states every run's properties itself, from the target
            // document, so a replacement must not clear the background first: the
            // clear writes a run-property change that the provenance pass takes
            // straight back, and the reader is left with a revision whose before
            // and after are the same.
            replacementBackground: "keep",
            // The revised document's own references, carried as it holds them:
            // one it never defines (a dangling `w:pStyle` is common in generated
            // packages) is reproduced, not refused, or the paragraph would be lost.
            undefinedReferences: "keep",
          }),
        );
      if (nextRevisionId === undefined) {
        // Only a host bridge that does not allocate ids itself omits this, and
        // the comparison drives the in-process applier.
        panic(
          "The applier did not report where it left the revision-id counter",
          {
            story: pair.baseStory,
          },
        );
      }
      idSeed = nextRevisionId;
      documentChanged = true;
      appliedOperations.push(...applied);
      skippedOperations.push(...skipped);
      const refused = skipped.filter(
        ({ reason }) => getCompareSkipDisposition(reason) === "fatal",
      );
      if (refused.length > 0) {
        return Result.err(
          new CompareDocxApplyError({
            message:
              "Some derived operations were refused, so the result would not match the target.",
            skipped: refused,
          }),
        );
      }
    }

    const describedTargetIds = new Set<string>();
    for (const change of plan.changes) {
      switch (change.kind) {
        case "insert":
        case "replace":
        case "move":
        case "merge":
        case "paragraph-format":
        case "format":
        case "run-format":
        case "inline-atom":
          describedTargetIds.add(change.targetBlockId);
          break;
        case "split":
        case "table-insert":
        case "table-row-insert":
        case "table-column-insert":
          for (const id of change.targetBlockIds) describedTargetIds.add(id);
          break;
        case "delete":
        case "section-properties":
        case "table-delete":
        case "table-row-delete":
        case "table-column-delete":
        case "numbering":
          break;
        default: {
          const unreachable: never = change;
          return panic("Unhandled comparison change", { change: unreachable });
        }
      }
    }
    // Each paragraph the plan inserted whole takes the revised paragraph's
    // own content, before the passes that align the rest of the story.
    const insertedContent = comparisonAccess.writeInsertedParagraphContent({
      story: pair.baseStory,
      targetReviewer,
      targetStory: pair.targetStory,
      targetSnapshot: pair.targetSnapshot,
      revisionStamp: { date: revisionStamp.date, idSeed },
      originalRevisionIdSeed: revisionStamp.idSeed,
      ...(targetStyleReferences !== undefined && {
        styleReferences: targetStyleReferences,
      }),
    });
    idSeed = insertedContent.nextRevisionId;
    documentChanged ||= insertedContent.documentChanged;
    const atoms = comparisonAccess.matchInlineAtoms({
      story: pair.baseStory,
      targetReviewer,
      targetStory: pair.targetStory,
      targetSnapshot: pair.targetSnapshot,
      noteReferenceLabels: noteReferenceLabelsOf(pair),
      baseNotes,
      revisionStamp: { date: revisionStamp.date, idSeed },
      originalRevisionIdSeed: revisionStamp.idSeed,
      maxRanges: remainingProvenanceRanges,
    });
    switch (atoms.status) {
      case "matched": {
        idSeed = atoms.nextRevisionId;
        remainingProvenanceRanges -= atoms.rangeCount;
        documentChanged ||= atoms.documentChanged;
        const changedAtomTargetIds = new Set(atoms.changedTargetBlockIds);
        for (const block of pair.targetSnapshot.blocks) {
          if (
            !changedAtomTargetIds.has(block.id) ||
            describedTargetIds.has(block.id)
          )
            continue;
          changes.push({
            kind: "inline-atom",
            location: {
              story: pair.baseStory,
              ...(block.table ? { cell: block.table } : {}),
            },
            targetBlockId: block.id,
            text: block.text,
          });
        }
        break;
      }
      case "unalignable":
        failures.push({
          invariant: "accept-reproduces-target",
          cause: "inline-structure",
          story: pair.baseStory,
          detail: describeInlineAtomRefusal(atoms.refusal),
        });
        break;
      case "budget-exceeded":
        return Result.err(
          new CompareDocxOperationLimitError({
            message:
              "The comparison exceeds its inline presentation range budget.",
            limit: MAX_COMPARE_OPERATIONS,
          }),
        );
      default: {
        const unreachable: never = atoms;
        return panic("Unhandled inline atom projection result", {
          result: unreachable,
        });
      }
    }

    const provenance = comparisonAccess.matchInlineProvenance({
      story: pair.baseStory,
      targetReviewer,
      targetStory: pair.targetStory,
      targetSnapshot: pair.targetSnapshot,
      revisionStamp: { date: revisionStamp.date, idSeed },
      originalRevisionIdSeed: revisionStamp.idSeed,
      maxRanges: remainingProvenanceRanges,
    });
    switch (provenance.status) {
      case "matched": {
        idSeed = provenance.nextRevisionId;
        remainingProvenanceRanges -= provenance.rangeCount;
        documentChanged ||= provenance.documentChanged;
        const changedTargetIds = new Set(provenance.changedTargetBlockIds);
        for (const block of pair.targetSnapshot.blocks) {
          if (
            !changedTargetIds.has(block.id) ||
            describedTargetIds.has(block.id)
          )
            continue;
          changes.push({
            kind: "run-format",
            location: {
              story: pair.baseStory,
              ...(block.table ? { cell: block.table } : {}),
            },
            targetBlockId: block.id,
            text: block.text,
          });
        }
        break;
      }
      case "unalignable":
        failures.push({
          invariant: "accept-reproduces-target",
          cause: "inline-formatting",
          story: pair.baseStory,
          detail:
            provenance.detail ??
            "authored run properties could not be aligned to the revised content",
        });
        break;
      case "budget-exceeded":
        return Result.err(
          new CompareDocxOperationLimitError({
            message:
              "The comparison exceeds its inline presentation range budget.",
            limit: MAX_COMPARE_OPERATIONS,
          }),
        );
      default: {
        const unreachable: never = provenance;
        return panic("Unhandled authored inline projection result", {
          result: unreachable,
        });
      }
    }
    if (pair.baseStory.type === "main") {
      let boundaryRequiresFolio = false;
      const insertedBoundaries = comparisonAccess.stageMappedSectionBoundaries({
        target: sourceDocumentOf(pair.targetSnapshot),
        originalRevisionIdSeed: revisionStamp.idSeed,
        maxRanges: remainingProvenanceRanges,
        revision: { date: revisionStamp.date, idSeed },
        mapTargetProperties: ({ kind, current, target }) => {
          if (kind === "inserted") {
            const inserted = stageInsertedSectionProperties({
              target,
              relationshipIds,
            });
            return inserted ? { kind: "inserted", target: inserted } : null;
          }
          if (current === undefined) return null;
          const staged = safelyStageSectionProperties({
            current,
            target,
            relationshipIds,
            revisionFormat,
          });
          if (staged && sectionReferenceHistory(staged) !== undefined)
            boundaryRequiresFolio = true;
          return staged ? { kind: "retained", ...staged } : null;
        },
      });
      switch (insertedBoundaries.status) {
        case "matched":
          remainingProvenanceRanges -= insertedBoundaries.rangeCount;
          idSeed = insertedBoundaries.nextRevisionId;
          documentChanged ||= insertedBoundaries.documentChanged;
          if (boundaryRequiresFolio)
            folioRequirements.add("section-reference-history");
          break;
        case "unalignable":
          break;
        case "budget-exceeded":
          return Result.err(
            new CompareDocxOperationLimitError({
              message:
                "The comparison exceeds its section boundary range budget.",
              limit: MAX_COMPARE_OPERATIONS,
            }),
          );
        default: {
          const unreachable: never = insertedBoundaries;
          return panic("Unhandled inserted section boundary result", {
            result: unreachable,
          });
        }
      }
    }
    if (
      plan.operations.length === 0 &&
      !geometryChanged &&
      atoms.status === "matched" &&
      atoms.rangeCount === 0 &&
      provenance.status === "matched" &&
      provenance.rangeCount === 0 &&
      pair.baseStory.type !== "main"
    ) {
      continue;
    }
    edited.push({ pair, plan, rawBaseSnapshot, baseBeforeGeometry });
  }

  // Read once every story is edited: the redline handed back is the one each
  // story is checked in, and the stories share one resolved copy of it.
  for (const { pair, plan, rawBaseSnapshot, baseBeforeGeometry } of edited) {
    const acceptedSnapshot = comparisonAccess.snapshotReviewedStory({
      story: pair.baseStory,
      view: "final",
    });
    const acceptFailure = classifyProjectionMismatch({
      invariant: "accept-reproduces-target",
      story: pair.baseStory,
      actual: acceptedSnapshot?.blocks ?? [],
      expected: pair.targetSnapshot.blocks,
    });
    if (acceptFailure) {
      failures.push(acceptFailure);
    } else {
      const formattingFailure = formattingRoundTripFailure({
        invariant: "accept-reproduces-target",
        story: pair.baseStory,
        changes: plan.changes,
        actualBlocks: acceptedSnapshot?.blocks ?? [],
        expectedBlocks: pair.targetSnapshot.blocks,
        expectedBlockId: ({ targetBlockId }) => targetBlockId,
      });
      if (formattingFailure) {
        failures.push(formattingFailure);
      }
    }
    const acceptedProvenance = acceptedSnapshot
      ? authoredInlineProvenanceDifference(
          acceptedSnapshot,
          pair.targetSnapshot,
        )
      : undefined;
    if (acceptedProvenance !== undefined) {
      failures.push({
        invariant: "accept-reproduces-target",
        cause: "inline-formatting",
        story: pair.baseStory,
        detail: `accepted authored run properties differ from the revised document: ${acceptedProvenance}`,
      });
    }
    if (
      acceptedSnapshot &&
      !sameInlineAtoms(
        sourceDocumentOf(acceptedSnapshot),
        sourceDocumentOf(pair.targetSnapshot),
      )
    ) {
      failures.push({
        invariant: "accept-reproduces-target",
        cause: "inline-structure",
        story: pair.baseStory,
        detail: "accepted inline atoms differ from the revised document",
      });
    }
    if (pair.baseStory.type === "main" && acceptedSnapshot) {
      const sectionBoundaries = compareSectionBoundaryProperties({
        current: sourceDocumentOf(acceptedSnapshot),
        target: sourceDocumentOf(pair.targetSnapshot),
        mapTargetProperties: (target) =>
          stageInsertedSectionProperties({ target, relationshipIds }),
      });
      if (
        sectionBoundaries.status === "unalignable" ||
        sectionBoundaries.changes.length > 0
      ) {
        failures.push({
          invariant: "accept-reproduces-target",
          cause: "section-properties",
          story: pair.baseStory,
          detail:
            sectionBoundaries.status === "unalignable"
              ? sectionBoundaries.detail
              : "accepted paragraph section properties differ from the revised document",
        });
      }
    }
    const rejectedSnapshot = comparisonAccess.snapshotReviewedStory({
      story: pair.baseStory,
      view: "original",
    });
    const rejectFailure = classifyProjectionMismatch({
      invariant: "reject-reproduces-base",
      story: pair.baseStory,
      actual: rejectedSnapshot?.blocks ?? [],
      expected: rawBaseSnapshot.blocks,
    });
    if (rejectFailure) {
      failures.push(rejectFailure);
    } else {
      const formattingFailure = formattingRoundTripFailure({
        invariant: "reject-reproduces-base",
        story: pair.baseStory,
        changes: plan.changes,
        actualBlocks: rejectedSnapshot?.blocks ?? [],
        expectedBlocks: rawBaseSnapshot.blocks,
        expectedBlockId: ({ baseBlockId }) => baseBlockId,
      });
      if (formattingFailure) {
        failures.push(formattingFailure);
      }
    }
    const rejectedProvenance = rejectedSnapshot
      ? authoredInlineProvenanceDifference(rejectedSnapshot, rawBaseSnapshot)
      : undefined;
    if (rejectedProvenance !== undefined) {
      failures.push({
        invariant: "reject-reproduces-base",
        cause: "inline-formatting",
        story: pair.baseStory,
        detail: `rejected authored run properties differ from the base document: ${rejectedProvenance}`,
      });
    }
    if (
      rejectedSnapshot &&
      !sameInlineAtoms(
        sourceDocumentOf(rejectedSnapshot),
        sourceDocumentOf(rawBaseSnapshot),
      )
    ) {
      failures.push({
        invariant: "reject-reproduces-base",
        cause: "inline-structure",
        story: pair.baseStory,
        detail: "rejected inline atoms differ from the base document",
      });
    }
    if (pair.baseStory.type === "main" && rejectedSnapshot) {
      const sectionBoundaries = compareSectionBoundaryProperties({
        current: sourceDocumentOf(rejectedSnapshot),
        target: sourceDocumentOf(rawBaseSnapshot),
      });
      if (
        sectionBoundaries.status === "unalignable" ||
        sectionBoundaries.changes.length > 0
      ) {
        failures.push({
          invariant: "reject-reproduces-base",
          cause: "section-properties",
          story: pair.baseStory,
          detail:
            sectionBoundaries.status === "unalignable"
              ? sectionBoundaries.detail
              : "rejected paragraph section properties differ from the base document",
        });
      }
    }
    // The block projection says which cell every paragraph landed in and
    // nothing about the cell. A table's own properties need their own
    // comparison, or a redline that reproduces every word and none of the
    // widths, spans, shading or borders passes the self-check. Checked after
    // the blocks, because a block in the wrong container is the finding a
    // reader needs first and a geometry difference follows from it.
    const geometryAcceptFailure = classifyGeometryMismatch({
      invariant: "accept-reproduces-target",
      story: pair.baseStory,
      actual: projectTableGeometry(
        acceptedSnapshot ? storyTablesOf(acceptedSnapshot) : [],
      ),
      expected: projectTableGeometry(storyTablesOf(pair.targetSnapshot)),
    });
    if (geometryAcceptFailure) {
      failures.push(geometryAcceptFailure);
    }
    const geometryRejectFailure = classifyGeometryMismatch({
      invariant: "reject-reproduces-base",
      story: pair.baseStory,
      actual: projectTableGeometry(
        rejectedSnapshot ? storyTablesOf(rejectedSnapshot) : [],
      ),
      expected: baseBeforeGeometry,
    });
    if (geometryRejectFailure) {
      failures.push(geometryRejectFailure);
    }
  }
  // Each view's final section, as resolution leaves it: the staged change is
  // what the views are checked by, not what they are trusted to hold.
  if (finalSectionComparison.status !== "unsupported") {
    const finalSectionChecks = [
      {
        invariant: "accept-reproduces-target",
        view: "final",
        expected: acceptedFinalSection({
          base: baseFinalSection,
          target: targetFinalSection ?? {},
          relationshipIds,
        }),
        reproduced: "revised",
      },
      {
        invariant: "reject-reproduces-base",
        view: "original",
        expected: baseFinalSection,
        reproduced: "base",
      },
    ] as const;
    for (const { invariant, view, expected, reproduced } of finalSectionChecks)
      if (
        expected === null ||
        !finalSectionAgrees({
          actual: comparisonAccess.resolvedFinalSection(view),
          expected,
        })
      )
        failures.push({
          invariant,
          cause: "section-properties",
          story: { type: "main" },
          detail: `the ${view === "final" ? "accepted" : "rejected"} final section differs from the ${reproduced} document's`,
        });
  }
  const firstFolioRequirement = [...folioRequirements].at(0);
  return Result.ok({
    changes,
    applied: appliedOperations,
    skipped: skippedOperations,
    verification:
      failures.length === 0
        ? { status: "verified" }
        : { status: "unverified", failures },
    documentChanged,
    compatibility:
      firstFolioRequirement === undefined
        ? { status: "standard-ooxml" }
        : {
            status: "requires-folio",
            reasons: [
              firstFolioRequirement,
              ...[...folioRequirements].slice(1),
            ],
          },
  });
};

/**
 * Stage 4: the result package, with every ZIP entry date pinned.
 *
 * A comparison that found nothing returns the base bytes as they arrived. A
 * change is only ever reported alongside the operations that realize it, so no
 * operations means no changes, and re-serializing then rewrites a document
 * nobody edited: on a 2,200-block pair that was a second of work to reproduce
 * the input.
 *
 * Unless the base carried revisions of its own. Then the compared base was its
 * accepted view, the arriving bytes are a different document, and handing them
 * back would make rejecting the result land before the previous reviewer's
 * edits rather than after them.
 *
 * The short-circuit lives here rather than in {@link compareDocx} so that
 * every caller of the stages sees the same decision. Putting it in the
 * composition let the benchmark's own composition disagree with the shipped
 * one within a single run.
 */
export const serializeComparison = async (
  {
    baseBuffer,
    baseCarriedRevisions,
    reviewer,
    packageDate,
    revisionStamp,
  }: ParsedComparison,
  { documentChanged }: AppliedComparison,
): Promise<
  Result<
    ArrayBuffer,
    CompareDocxSerializeError | CompareDocxFinalParagraphMarkError
  >
> => {
  if (!baseCarriedRevisions && !documentChanged) {
    return Result.ok(baseBuffer);
  }
  const document = reviewer.toDocument();
  // A revision on the paragraph that ends a container asks a consumer to merge
  // it with a paragraph that is not there, or to close a break back over one,
  // and neither is an edit that can be carried out. Nothing downstream can
  // recover from that, so it is fatal under either `onUnverified` setting:
  // unlike an unproven redline there is no partial result worth handing back.
  //
  // Scoped to the revisions this comparison minted. A base can arrive carrying
  // one on a paragraph of a part no story mounts, so resolving to its accepted
  // view does not reach it; folio preserves what it parses, and refusing the
  // comparison would report the base's own bytes as this call's doing.
  const revisions = revisedFinalParagraphMarks(document, {
    since: revisionStamp.idSeed,
  });
  const [first] = revisions;
  if (first !== undefined) {
    return Result.err(
      new CompareDocxFinalParagraphMarkError({
        message:
          `A container's final paragraph mark carries a ${first.kind}, which no ` +
          `consumer can resolve: ${first.container} paragraph ` +
          `${String(first.paragraphIndex)}.`,
        revisions,
      }),
    );
  }
  return await Result.tryPromise({
    try: async () =>
      await withFixedPackageDates(await reviewer.toBuffer(), packageDate),
    catch: (cause) =>
      compareDocxSerializeError(
        "The compared document could not be serialized",
        cause,
      ),
  });
};

/**
 * Compare `base` against `target` and return `base` carrying the tracked
 * changes that turn it into `target`, alongside the change list describing
 * them.
 *
 * The result is verified by default: a redline whose round trip cannot be
 * proven is refused rather than returned, because one that reads plausibly and
 * is wrong is worse than none. `onUnverified: "emit"` asks for the opposite
 * trade — the best redline available, plus the typed list of what could not be
 * represented — for a caller that would rather show something and say what is
 * missing.
 */
export const compareDocx = async (
  base: ArrayBuffer,
  target: ArrayBuffer,
  options: CompareDocxOptions,
): Promise<Result<CompareResult, CompareDocxError>> => {
  const parsed = await parseComparison(base, target, options);
  if (parsed.isErr()) {
    return Result.err(parsed.error);
  }
  const planned = planComparison(parsed.value);
  if (planned.isErr()) {
    return Result.err(planned.error);
  }
  const applied = applyComparison(parsed.value, planned.value);
  if (applied.isErr()) {
    return Result.err(applied.error);
  }
  const { changes, verification } = applied.value;
  // A reference to a note the base does not have stays the marker text the
  // operations wrote. Emitted, that text would read as a reference and be
  // none, so it is refused under either `onUnverified` setting.
  const missingNote =
    verification.status === "unverified"
      ? verification.failures.find(
          ({ detail }) => detail === MISSING_NOTE_DETAIL,
        )
      : undefined;
  if (
    verification.status === "unverified" &&
    (missingNote !== undefined ||
      (options.onUnverified ?? "refuse") === "refuse")
  ) {
    const firstFailure = missingNote ?? verification.failures[0];
    if (firstFailure === undefined) {
      panic("An unverified comparison reported no failing invariant");
    }
    return Result.err(
      new CompareDocxRoundTripError({
        message: `The generated tracked changes do not satisfy ${firstFailure.invariant}: ${firstFailure.detail}`,
        story: firstFailure.story,
        invariant: firstFailure.invariant,
        cause: firstFailure.cause,
        failures: verification.failures,
      }),
    );
  }
  const serialized = await serializeComparison(parsed.value, applied.value);
  if (serialized.isErr()) {
    return Result.err(serialized.error);
  }
  return Result.ok({
    buffer: serialized.value,
    changes,
    verification,
    compatibility: applied.value.compatibility,
    unsupported: parsed.value.unsupported,
  });
};
