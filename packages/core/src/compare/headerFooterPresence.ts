import { statesNoBorder } from "@stll/docx-core/model";

import { createStyleResolver } from "../prosemirror/styles/styleResolver";
/**
 * A header or footer only one side of a comparison references.
 *
 * A final section's `w:headerReference` and `w:footerReference` sit outside
 * what a tracked section change (`w:sectPrChange`, CT_SectPrBase) can record,
 * so standard markup cannot track adding or removing one. The comparison
 * instead compares the part against an empty story on the side that lacks it,
 * tracks its content, and keeps the reference on both views. That is exact
 * only where a reference to the empty story renders as no reference at all:
 *
 * - the story is one empty paragraph with no properties, no watermark;
 * - no earlier section states that slot, so the absent reference inherits
 *   nothing (ECMA-376 Part 1, §17.10.5);
 * - the empty paragraph fits between the header (footer) distance and the
 *   top (bottom) margin, so it does not move the body.
 *
 * Anything else is refused, and the comparison reports the section.
 */
import type {
  Document,
  FooterReference,
  HeaderFooterType,
  HeaderReference,
  SectionProperties,
} from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";

/** folio's page geometry when a section states none (`paged-layout/sectionGeometry.ts`), in twips. */
const DEFAULT_PAGE_MARGIN = 1440;
const DEFAULT_HEADER_FOOTER_DISTANCE = 720;
/** The size OOXML gives text that states none (§17.3.2.38), in half-points. */
const DEFAULT_FONT_SIZE_HALF_POINTS = 20;
/**
 * An upper bound on a line's height in ems of its font size. Text faces
 * measure 1.1 to 1.4 em from ascent to descent; the bound leaves room for
 * the tallest common ones.
 */
const LINE_HEIGHT_BOUND_EM = 2;
const TWIPS_PER_POINT = 20;
const AUTO_LINE_UNIT = 240;

export type HeaderFooterKind = "header" | "footer";

export type HeaderFooterSlot = {
  kind: HeaderFooterKind;
  type: HeaderFooterType;
};

/** A final section's header and footer references, by slot. */
export type SectionReferences = {
  headerReferences: HeaderReference[] | undefined;
  footerReferences: FooterReference[] | undefined;
};

/**
 * The paragraph fields that state no formatting and no content. The
 * attributes `w:p` keeps without a field of their own are its revision-session
 * ids (`w:rsidR` and its family), which an emptied paragraph keeps.
 */
const IDENTITY_FIELDS: ReadonlySet<string> = new Set([
  "type",
  "content",
  "paraId",
  "textId",
  "preservedAttributes",
]);

const storyOf = (
  document: Document,
  kind: HeaderFooterKind,
  relationshipId: string,
) =>
  (kind === "header"
    ? document.package.headers
    : document.package.footers
  )?.get(relationshipId);

/** Zero-width markers a page does not show: a bookmark's ends. */
const UNSEEN_MARKERS: ReadonlySet<string> = new Set([
  "bookmarkStart",
  "bookmarkEnd",
]);

/**
 * Whether the story is one paragraph with no properties, no watermark and
 * nothing a page shows.
 */
const isBlankStory = (
  document: Document,
  kind: HeaderFooterKind,
  relationshipId: string,
): boolean => {
  const story = storyOf(document, kind, relationshipId);
  if (
    story === undefined ||
    story.watermark !== undefined ||
    story.rawWatermarkXml !== undefined ||
    story.content.length !== 1
  )
    return false;
  const paragraph = story.content.at(0);
  return (
    paragraph?.type === "paragraph" &&
    paragraph.content.every(({ type }) => UNSEEN_MARKERS.has(type)) &&
    Object.entries(paragraph).every(
      ([field, value]) => value === undefined || IDENTITY_FIELDS.has(field),
    )
  );
};

/** Whether a section before the final one states the slot, which an absent reference inherits. */
const earlierSectionStates = (
  document: Document,
  { kind, type }: HeaderFooterSlot,
): boolean =>
  document.package.document.content.some(
    (block) =>
      block.type === "paragraph" &&
      (kind === "header"
        ? block.sectionProperties?.headerReferences
        : block.sectionProperties?.footerReferences
      )?.some((reference) => reference.type === type) === true,
  );

/**
 * An upper bound on the height of an empty paragraph in the document's
 * default paragraph style, in twips; `Infinity` where the style draws or
 * spaces more than a line (a border, a frame, automatic spacing).
 */
const emptyParagraphHeightBound = (document: Document): number => {
  const { paragraphFormatting: paragraph, runFormatting: run } =
    createStyleResolver(document.package.styles).resolveParagraphStyle(
      undefined,
    );
  if (
    Object.values(paragraph?.borders ?? {}).some(
      (border) => border !== undefined && !statesNoBorder(border.style),
    ) ||
    paragraph?.frame !== undefined ||
    paragraph?.beforeAutospacing === true ||
    paragraph?.afterAutospacing === true
  )
    return Infinity;
  const halfPoints = Math.max(
    run?.fontSize ?? DEFAULT_FONT_SIZE_HALF_POINTS,
    run?.fontSizeCs ?? 0,
  );
  const natural = (halfPoints / 2) * TWIPS_PER_POINT * LINE_HEIGHT_BOUND_EM;
  const stated = paragraph?.lineSpacing;
  const rule = paragraph?.lineSpacingRule;
  let line: number;
  switch (rule) {
    case "exact":
      line = stated ?? natural;
      break;
    case "atLeast":
      line = Math.max(stated ?? 0, natural);
      break;
    case "auto":
    case undefined:
      line = (natural * (stated ?? AUTO_LINE_UNIT)) / AUTO_LINE_UNIT;
      break;
    default: {
      const unhandled: never = rule;
      return unhandled;
    }
  }
  return (paragraph?.spaceBefore ?? 0) + (paragraph?.spaceAfter ?? 0) + line;
};

type RoomOptions = {
  section: SectionProperties;
  kind: HeaderFooterKind;
  height: number;
};

/** Whether a header (footer) of `height` leaves the body where its margin puts it. */
const fitsMargin = ({ section, kind, height }: RoomOptions): boolean => {
  const margin =
    (kind === "header" ? section.marginTop : section.marginBottom) ??
    DEFAULT_PAGE_MARGIN;
  // A negative margin fixes the body edge whatever the header holds.
  if (margin < 0) return true;
  if (
    section.docGrid?.type === "lines" ||
    section.docGrid?.type === "linesAndChars"
  )
    return false;
  const distance =
    (kind === "header" ? section.headerDistance : section.footerDistance) ??
    DEFAULT_HEADER_FOOTER_DISTANCE;
  return distance + height <= margin;
};

export type AbsentReferenceOptions = {
  /** The side without the reference, holding the empty story the comparison made for it. */
  document: Document;
  /** That side's final section. */
  section: SectionProperties;
  slot: HeaderFooterSlot;
  /** The empty story, in `document`. */
  relationshipId: string;
  /** The package whose default paragraph style the result lays the story out in. */
  styles: Document;
};

/** Whether referencing the empty story renders exactly as not referencing one. */
export const rendersAsAbsentReference = ({
  document,
  section,
  slot,
  relationshipId,
  styles,
}: AbsentReferenceOptions): boolean =>
  isBlankStory(document, slot.kind, relationshipId) &&
  !earlierSectionStates(document, slot) &&
  fitsMargin({
    section,
    kind: slot.kind,
    height: emptyParagraphHeightBound(styles),
  });

type ReferenceUnionOptions = {
  kind: HeaderFooterKind;
  /** The base's references. */
  base: readonly HeaderReference[] | undefined;
  /** The target's references, already named by the base's relationship ids. */
  target: readonly HeaderReference[] | undefined;
  /** Whether a reference only `side` states renders as none on the other side. */
  admits: (options: {
    side: "base" | "target";
    slot: HeaderFooterSlot;
    relationshipId: string;
  }) => boolean;
};

/**
 * One reference per slot either side states, each naming the base's story;
 * `null` where both name different stories for one slot, or a one-sided
 * reference would render differently from none.
 */
export const unionReferences = ({
  kind,
  base,
  target,
  admits,
}: ReferenceUnionOptions): HeaderReference[] | undefined | null => {
  if (base === undefined && target === undefined) return undefined;
  const union: HeaderReference[] = [];
  const targetByType = new Map(
    (target ?? []).map((reference) => [reference.type, reference]),
  );
  for (const reference of base ?? []) {
    const other = targetByType.get(reference.type);
    targetByType.delete(reference.type);
    if (other !== undefined) {
      if (other.rId !== reference.rId) return null;
    } else if (
      !admits({
        side: "base",
        slot: { kind, type: reference.type },
        relationshipId: reference.rId,
      })
    )
      return null;
    union.push({ type: reference.type, rId: reference.rId });
  }
  for (const reference of targetByType.values()) {
    if (
      !admits({
        side: "target",
        slot: { kind, type: reference.type },
        relationshipId: reference.rId,
      })
    )
      return null;
    union.push({ type: reference.type, rId: reference.rId });
  }
  return union;
};

/** A resolved view's final section, with the package that holds its stories. */
export type ResolvedFinalSection = {
  properties: SectionProperties | undefined;
  document: Document;
};

type FinalSectionAgreementOptions = {
  actual: ResolvedFinalSection;
  /** What the view must reproduce, named by the result's relationship ids. */
  expected: SectionProperties | undefined;
};

const sectionWithoutReferences = ({
  headerReferences: _headers,
  footerReferences: _footers,
  propertyChanges: _changes,
  ...rest
}: SectionProperties): SectionProperties => rest;

type ReferencesAgreementOptions = {
  kind: HeaderFooterKind;
  actual: ResolvedFinalSection;
  actualReferences: readonly (HeaderReference | FooterReference)[] | undefined;
  expectedReferences:
    readonly (HeaderReference | FooterReference)[] | undefined;
};

const referencesAgree = ({
  kind,
  actual,
  actualReferences,
  expectedReferences,
}: ReferencesAgreementOptions): boolean => {
  const expectedByType = new Map(
    (expectedReferences ?? []).map(({ type, rId }) => [type, rId]),
  );
  for (const { type, rId } of actualReferences ?? []) {
    const expected = expectedByType.get(type);
    expectedByType.delete(type);
    if (expected === rId) continue;
    if (expected !== undefined) return false;
    if (
      !rendersAsAbsentReference({
        document: actual.document,
        section: actual.properties ?? {},
        slot: { kind, type },
        relationshipId: rId,
        styles: actual.document,
      })
    )
      return false;
  }
  return expectedByType.size === 0;
};

/**
 * Whether a resolved view's final section is the expected one: the same
 * properties and references, but for a reference the view adds that names a
 * story rendering there as none.
 */
export const finalSectionAgrees = ({
  actual,
  expected,
}: FinalSectionAgreementOptions): boolean => {
  const actualSection = actual.properties ?? {};
  const expectedSection = expected ?? {};
  return (
    canonicalJson(sectionWithoutReferences(actualSection)) ===
      canonicalJson(sectionWithoutReferences(expectedSection)) &&
    referencesAgree({
      kind: "header",
      actual,
      actualReferences: actualSection.headerReferences,
      expectedReferences: expectedSection.headerReferences,
    }) &&
    referencesAgree({
      kind: "footer",
      actual,
      actualReferences: actualSection.footerReferences,
      expectedReferences: expectedSection.footerReferences,
    })
  );
};
