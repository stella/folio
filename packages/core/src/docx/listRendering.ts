import type { ListRendering, RecordField } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import { computeListRendering, type NumberingMap } from "./numberingParser";

// Paragraph counters and folded fields do not belong to the numbering definition.
const RENDERING_FIELDS = {
  marker: { key: "marker", source: "paragraph" },
  foldedMarkerSuffix: { key: "foldedMarkerSuffix", source: "paragraph" },
  implicitChildLevelAdvances: {
    key: "implicitChildLevelAdvances",
    source: "paragraph",
  },
  markerSecondSlotOffsetTwips: {
    key: "markerSecondSlotOffsetTwips",
    source: "paragraph",
  },
  markerLanguage: { key: "markerLanguage", source: "paragraph" },
  markerTemplate: { key: "markerTemplate", source: "definition" },
  level: { key: "level", source: "definition" },
  numId: { key: "numId", source: "definition" },
  isBullet: { key: "isBullet", source: "definition" },
  isLegal: { key: "isLegal", source: "definition" },
  numFmt: { key: "numFmt", source: "definition" },
  markerHidden: { key: "markerHidden", source: "definition" },
  markerFormatting: { key: "markerFormatting", source: "definition" },
  markerAlignment: { key: "markerAlignment", source: "definition" },
  markerAllCaps: { key: "markerAllCaps", source: "definition" },
  markerSuffix: { key: "markerSuffix", source: "definition" },
  levelTabs: { key: "levelTabs", source: "definition" },
  levelNumFmts: { key: "levelNumFmts", source: "definition" },
  levelStarts: { key: "levelStarts", source: "definition" },
  abstractNumId: { key: "abstractNumId", source: "definition" },
  startOverride: { key: "startOverride", source: "definition" },
} as const satisfies {
  [Key in RecordField<ListRendering>]-?: {
    key: Key;
    source: "paragraph" | "definition";
  };
};

const DEFINITION_FIELDS = Object.values(RENDERING_FIELDS).filter(
  (field) => field.source === "definition",
);

/** Compare scalar fields directly; only nested records need canonical ordering. */
export const listRenderingDefinitionsMatch = (
  left: ListRendering,
  right: ListRendering,
): boolean => {
  for (const { key } of DEFINITION_FIELDS) {
    const before = left[key];
    const after = right[key];
    if (before === after) continue;
    if (typeof before !== "object" || typeof after !== "object") return false;
    if (canonicalJson(before) !== canonicalJson(after)) return false;
  }
  return true;
};

export type ListRenderingDefinition = {
  rendering: ListRendering | null;
  nextSlotOffset: number | undefined;
};

/** Resolve numbering facts independently of any paragraph's cached counters. */
export const resolveListRenderingDefinition = (
  numPr: { numId: number; ilvl?: number },
  numbering: NumberingMap | undefined,
): ListRenderingDefinition => {
  const nextLevel = numbering?.getLevel(numPr.numId, (numPr.ilvl ?? 0) + 1);
  return {
    rendering:
      numbering === undefined ? null : computeListRendering(numPr, numbering),
    nextSlotOffset:
      nextLevel?.pPr?.hangingIndent === true &&
      nextLevel.pPr.indentFirstLine !== undefined &&
      nextLevel.pPr.indentFirstLine < 0
        ? -nextLevel.pPr.indentFirstLine
        : undefined,
  };
};

/** Keep content-derived counter/folded-field facts only while their definition is current. */
export const resolveCachedListRendering = (
  cached: ListRendering | undefined,
  { rendering, nextSlotOffset }: ListRenderingDefinition,
): ListRendering | null => {
  if (rendering === null) return null;
  return cached !== undefined &&
    listRenderingDefinitionsMatch(cached, rendering) &&
    (cached.markerSecondSlotOffsetTwips === undefined ||
      cached.markerSecondSlotOffsetTwips === nextSlotOffset)
    ? cached
    : rendering;
};
