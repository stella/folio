/**
 * The one table that ties `Paragraph.listRendering` to the editor's `list*`
 * attrs. Both projections (model → attrs in `toProseDoc`, attrs → model in
 * `fromProseDoc`) and the cleared-attr set derive from it, so a field added
 * to `ListRendering` without a projection fails to compile instead of being
 * silently dropped on the way out of the editor.
 *
 * `level` and `numId` are not here: they travel in `numPr`.
 */

import type { ListRendering, RecordField } from "../types/document";
import {
  effectiveParagraphNumberingReference,
  type ParagraphNumberingBoundarySources,
  paragraphNumberingSourcesFromBoundary,
} from "./numberingAttr";
import type { ParagraphAttrs } from "./schema/nodes";

/** `ListRendering` fields that have their own editor attr. */
export type ListRenderingAttrField = Exclude<
  RecordField<ListRendering>,
  "level" | "numId"
>;

export const LIST_RENDERING_ATTR_BY_FIELD: {
  readonly marker: "listMarker";
  readonly markerTemplate: "listMarkerTemplate";
  readonly foldedMarkerSuffix: "listFoldedMarkerSuffix";
  readonly isBullet: "listIsBullet";
  readonly isLegal: "listIsLegal";
  readonly numFmt: "listNumFmt";
  readonly markerHidden: "listMarkerHidden";
  readonly markerFormatting: "listMarkerFormatting";
  readonly markerAlignment: "listMarkerAlignment";
  readonly markerAllCaps: "listMarkerAllCaps";
  readonly markerSuffix: "listMarkerSuffix";
  readonly markerLanguage: "listMarkerLanguage";
  readonly levelTabs: "listLevelTabs";
  readonly levelNumFmts: "listLevelNumFmts";
  readonly levelStarts: "listLevelStarts";
  readonly abstractNumId: "listAbstractNumId";
  readonly startOverride: "listStartOverride";
  readonly implicitChildLevelAdvances: "listImplicitChildLevelAdvances";
  readonly markerSecondSlotOffsetTwips: "listMarkerSecondSlotOffsetTwips";
} = {
  marker: "listMarker",
  markerTemplate: "listMarkerTemplate",
  foldedMarkerSuffix: "listFoldedMarkerSuffix",
  isBullet: "listIsBullet",
  isLegal: "listIsLegal",
  numFmt: "listNumFmt",
  markerHidden: "listMarkerHidden",
  markerFormatting: "listMarkerFormatting",
  markerAlignment: "listMarkerAlignment",
  markerAllCaps: "listMarkerAllCaps",
  markerSuffix: "listMarkerSuffix",
  markerLanguage: "listMarkerLanguage",
  levelTabs: "listLevelTabs",
  levelNumFmts: "listLevelNumFmts",
  levelStarts: "listLevelStarts",
  abstractNumId: "listAbstractNumId",
  startOverride: "listStartOverride",
  implicitChildLevelAdvances: "listImplicitChildLevelAdvances",
  markerSecondSlotOffsetTwips: "listMarkerSecondSlotOffsetTwips",
} as const satisfies Record<ListRenderingAttrField, keyof ParagraphAttrs>;

export type ListRenderingAttrKey =
  (typeof LIST_RENDERING_ATTR_BY_FIELD)[ListRenderingAttrField];

export const LIST_RENDERING_ATTR_KEYS: readonly ListRenderingAttrKey[] =
  Object.values(LIST_RENDERING_ATTR_BY_FIELD);

/** Every list attr, required, so a table entry without a projection is a compile error. */
type ListRenderingAttrPatch = {
  [K in ListRenderingAttrKey]-?: ParagraphAttrs[K] | undefined;
};

type OptionalListRenderingField = Exclude<
  ListRenderingAttrField,
  "marker" | "isBullet"
>;

/** Every optional `ListRendering` field, required, for the same reason. */
type OptionalListRenderingFields = {
  [F in OptionalListRenderingField]-?: ListRendering[F] | undefined;
};

const isDefinedEntry = ([, value]: [string, unknown]): boolean =>
  value !== undefined;

const definedAttrs = (
  patch: ListRenderingAttrPatch,
): Partial<Pick<ParagraphAttrs, ListRenderingAttrKey>> =>
  Object.fromEntries(Object.entries(patch).filter(isDefinedEntry));

const definedFields = (
  fields: OptionalListRenderingFields,
): Partial<Pick<ListRendering, OptionalListRenderingField>> =>
  Object.fromEntries(Object.entries(fields).filter(isDefinedEntry));

/**
 * Editor attrs carrying `rendering`. A falsy marker, flag or format is left
 * unset: the editor treats `null` and absent alike for those. An empty marker
 * is distinct from an absent one: it keeps a numbered paragraph a list item
 * while reserving the marker suffix's body spacing.
 */
export const listRenderingAttrPatch = (
  rendering: ListRendering,
): Partial<ParagraphAttrs> => {
  const patch: ListRenderingAttrPatch = {
    listMarker: rendering.marker ?? undefined,
    listMarkerTemplate: rendering.markerTemplate ?? undefined,
    listFoldedMarkerSuffix: rendering.foldedMarkerSuffix,
    listIsBullet: rendering.isBullet || undefined,
    listIsLegal: rendering.isLegal || undefined,
    listNumFmt: rendering.numFmt || undefined,
    listMarkerHidden: rendering.markerHidden || undefined,
    listMarkerFormatting: rendering.markerFormatting || undefined,
    listMarkerAlignment: rendering.markerAlignment || undefined,
    listMarkerAllCaps: rendering.markerAllCaps || undefined,
    listMarkerSuffix: rendering.markerSuffix || undefined,
    listMarkerLanguage: rendering.markerLanguage,
    listLevelTabs: rendering.levelTabs?.length
      ? rendering.levelTabs
      : undefined,
    listLevelNumFmts: rendering.levelNumFmts || undefined,
    listLevelStarts: rendering.levelStarts || undefined,
    listAbstractNumId: rendering.abstractNumId,
    listStartOverride: rendering.startOverride,
    listImplicitChildLevelAdvances: rendering.implicitChildLevelAdvances,
    listMarkerSecondSlotOffsetTwips: rendering.markerSecondSlotOffsetTwips,
  };
  return definedAttrs(patch);
};

/**
 * Whether `attrs` carry what their numbering level renders as. Only a level
 * the numbering defines gets a rendering (`toProseDoc` projects the parser's,
 * a list command or operation writes the level's), so a reference without one
 * names a level nothing defines: Word paints no marker for it.
 */
export const hasListRendering = (
  attrs: Pick<
    ParagraphAttrs,
    | "listMarker"
    | "listMarkerTemplate"
    | "listIsBullet"
    | "listIsLegal"
    | "listNumFmt"
  >,
): boolean => {
  if (attrs.listNumFmt === "none" && attrs.listIsLegal !== true) {
    return false;
  }

  return (
    attrs.listMarker != null ||
    attrs.listMarkerTemplate != null ||
    attrs.listIsBullet === true ||
    attrs.listNumFmt != null
  );
};

/** The attrs a rendering is read back from: a paragraph's, or a recorded previous state's. */
export type ListRenderingSourceAttrs = Pick<
  ParagraphAttrs,
  ListRenderingAttrKey
> &
  Partial<ParagraphNumberingBoundarySources>;

type ListRenderingFromAttrsOptions = {
  attrs: ListRenderingSourceAttrs;
  numId: number;
};

/**
 * Inverse of `listRenderingAttrPatch`. The caller decides whether the
 * paragraph is a list item at all; this only reassembles the fields.
 */
export const listRenderingFromAttrs = ({
  attrs,
  numId,
}: ListRenderingFromAttrsOptions): ListRendering => {
  const optional: OptionalListRenderingFields = {
    markerTemplate: attrs.listMarkerTemplate ?? undefined,
    foldedMarkerSuffix: attrs.listFoldedMarkerSuffix ?? undefined,
    isLegal: attrs.listIsLegal ?? undefined,
    numFmt: attrs.listNumFmt ?? undefined,
    markerHidden: attrs.listMarkerHidden ?? undefined,
    markerFormatting: attrs.listMarkerFormatting ?? undefined,
    markerAlignment: attrs.listMarkerAlignment ?? undefined,
    markerAllCaps: attrs.listMarkerAllCaps ?? undefined,
    markerSuffix: attrs.listMarkerSuffix ?? undefined,
    markerLanguage: attrs.listMarkerLanguage ?? undefined,
    levelTabs: attrs.listLevelTabs ?? undefined,
    levelNumFmts: attrs.listLevelNumFmts ?? undefined,
    levelStarts: attrs.listLevelStarts ?? undefined,
    abstractNumId: attrs.listAbstractNumId ?? undefined,
    startOverride: attrs.listStartOverride ?? undefined,
    implicitChildLevelAdvances:
      attrs.listImplicitChildLevelAdvances ?? undefined,
    markerSecondSlotOffsetTwips:
      attrs.listMarkerSecondSlotOffsetTwips ?? undefined,
  };
  const numbering = effectiveParagraphNumberingReference(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  );
  return {
    marker: attrs.listMarker ?? "",
    level: numbering?.ilvl ?? 0,
    numId,
    isBullet: attrs.listIsBullet ?? false,
    ...definedFields(optional),
  };
};
