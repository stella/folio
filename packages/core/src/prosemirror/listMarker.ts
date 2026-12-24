import { markLanguage } from "../docx/languageCounters";
import { resolveListTemplate } from "../docx/listTemplate";

export {
  resolveListTemplate,
  resolveListTemplateWithComponents,
} from "../docx/listTemplate";
export type {
  ResolvedListComponent,
  ResolvedListTemplate,
} from "../docx/listTemplate";
import {
  bulletMarkerFontName,
  convertBulletToUnicode,
} from "../docx/bulletMarkers";
import {
  paragraphNumberingLevel,
  paragraphNumberingReferenceId,
} from "../docx/numberingReference";
import { formatOoxmlCounter } from "../docx/ooxmlCounterFormatter";
import type { CounterFormat } from "../types/document";
import {
  hasListRendering,
  type ListRenderingAttrKey,
} from "./listRenderingAttrs";
import {
  effectiveParagraphNumbering,
  paragraphNumberingSourcesFromBoundary,
} from "./numberingAttr";
import type { ParagraphAttrs } from "./schema/nodes";

export type ListCounterState = {
  counters: Map<number, number[]>;
  abstractCounters: Map<number, number[]>;
  /** The levels of list instances a paragraph has used, as `numId:level`. */
  seenLevels: Set<string>;
  lastAdvancedNumId?: number;
};

export type ListCounterStreams = {
  final: ListCounterState;
  original: ListCounterState;
};

export type ListCounterStream = keyof ListCounterStreams;

export type AdvancedListMarker = {
  marker: string | null;
  counterAttrs: ParagraphAttrs;
  counterState: ListCounterState;
  stream: ListCounterStream;
  /** The language of the paragraph mark. */
  language: string | undefined;
};

export type VisibleListMarker = {
  marker: string | null;
  counterAttrs: ParagraphAttrs;
  counterState: ListCounterState;
  stream: ListCounterStream;
  advances: readonly AdvancedListMarker[];
};

export const MAX_LIST_LEVEL = 8;

export { LIST_RENDERING_ATTR_KEYS } from "./listRenderingAttrs";

export const CLEARED_LIST_RENDERING_ATTRS: Readonly<{
  listIsBullet: null;
  listIsLegal: null;
  listNumFmt: null;
  listMarker: null;
  listMarkerTemplate: null;
  listMarkerHidden: null;
  listMarkerFormatting: null;
  listMarkerAlignment: null;
  listMarkerSuffix: null;
  listMarkerAllCaps: null;
  listImplicitChildLevelAdvances: null;
  listFoldedMarkerSuffix: null;
  listMarkerSecondSlotOffsetTwips: null;
  listLevelNumFmts: null;
  listLevelStarts: null;
  listLevelTabs: null;
  listAbstractNumId: null;
  listStartOverride: null;
}> = Object.freeze({
  listIsBullet: null,
  listIsLegal: null,
  listNumFmt: null,
  listMarker: null,
  listMarkerTemplate: null,
  listMarkerHidden: null,
  listMarkerFormatting: null,
  listMarkerAlignment: null,
  listMarkerSuffix: null,
  listMarkerAllCaps: null,
  listImplicitChildLevelAdvances: null,
  listFoldedMarkerSuffix: null,
  listMarkerSecondSlotOffsetTwips: null,
  listLevelNumFmts: null,
  listLevelStarts: null,
  listLevelTabs: null,
  listAbstractNumId: null,
  listStartOverride: null,
} satisfies Record<ListRenderingAttrKey, null>);

export function createListCounterState(): ListCounterState {
  return {
    counters: new Map(),
    abstractCounters: new Map(),
    seenLevels: new Set(),
  };
}

export function cloneListCounterState(
  state: ListCounterState,
): ListCounterState {
  const clonedArrays = new Map<number[], number[]>();
  const cloneCounters = (source: number[]): number[] => {
    const existing = clonedArrays.get(source);
    if (existing) return existing;
    const cloned = [...source];
    clonedArrays.set(source, cloned);
    return cloned;
  };
  const counters = new Map<number, number[]>();
  for (const [numId, values] of state.counters) {
    counters.set(numId, cloneCounters(values));
  }
  const abstractCounters = new Map<number, number[]>();
  for (const [abstractNumId, values] of state.abstractCounters) {
    abstractCounters.set(abstractNumId, cloneCounters(values));
  }
  return {
    counters,
    abstractCounters,
    seenLevels: new Set(state.seenLevels),
    ...(state.lastAdvancedNumId !== undefined
      ? { lastAdvancedNumId: state.lastAdvancedNumId }
      : {}),
  };
}

function previousListAttrs(attrs: ParagraphAttrs): ParagraphAttrs | null {
  const change = attrs._propertyChanges?.at(0);
  if (!change) return null;
  const previous = change.previousFormatting ?? {};
  return {
    ...(previous.numPr == null ? {} : { numPr: previous.numPr }),
    ...(previous.numPrFromStyle == null
      ? {}
      : { numPrFromStyle: previous.numPrFromStyle }),
    ...(previous.listIsBullet !== undefined
      ? { listIsBullet: previous.listIsBullet }
      : {}),
    ...(previous.listIsLegal !== undefined
      ? { listIsLegal: previous.listIsLegal }
      : {}),
    ...(previous.listNumFmt !== undefined
      ? { listNumFmt: previous.listNumFmt }
      : {}),
    ...(previous.listMarker !== undefined
      ? { listMarker: previous.listMarker }
      : {}),
    ...(previous.listMarkerTemplate !== undefined
      ? { listMarkerTemplate: previous.listMarkerTemplate }
      : {}),
    ...(previous.listFoldedMarkerSuffix !== undefined
      ? { listFoldedMarkerSuffix: previous.listFoldedMarkerSuffix }
      : {}),
    ...(previous.listMarkerHidden !== undefined
      ? { listMarkerHidden: previous.listMarkerHidden }
      : {}),
    ...(previous.listMarkerFormatting !== undefined
      ? { listMarkerFormatting: previous.listMarkerFormatting }
      : {}),
    ...(previous.listMarkerAlignment !== undefined
      ? { listMarkerAlignment: previous.listMarkerAlignment }
      : {}),
    ...(previous.listMarkerSuffix !== undefined
      ? { listMarkerSuffix: previous.listMarkerSuffix }
      : {}),
    ...(previous.listMarkerAllCaps !== undefined
      ? { listMarkerAllCaps: previous.listMarkerAllCaps }
      : {}),
    ...(previous.listImplicitChildLevelAdvances !== undefined
      ? {
          listImplicitChildLevelAdvances:
            previous.listImplicitChildLevelAdvances,
        }
      : {}),
    ...(previous.listMarkerSecondSlotOffsetTwips !== undefined
      ? {
          listMarkerSecondSlotOffsetTwips:
            previous.listMarkerSecondSlotOffsetTwips,
        }
      : {}),
    ...(previous.listLevelNumFmts !== undefined
      ? { listLevelNumFmts: previous.listLevelNumFmts }
      : {}),
    ...(previous.listLevelStarts !== undefined
      ? { listLevelStarts: previous.listLevelStarts }
      : {}),
    ...(previous.listLevelTabs !== undefined
      ? { listLevelTabs: previous.listLevelTabs }
      : {}),
    ...(previous.listAbstractNumId !== undefined
      ? { listAbstractNumId: previous.listAbstractNumId }
      : {}),
    ...(previous.listStartOverride !== undefined
      ? { listStartOverride: previous.listStartOverride }
      : {}),
  };
}

/**
 * Advance the counter stream that paints this paragraph's marker. Normal
 * paragraphs advance both final and original streams; inserted/deleted list
 * paragraphs advance only the document view in which they exist.
 */
export function advanceVisibleListMarker(
  attrs: ParagraphAttrs,
  streams: ListCounterStreams,
): VisibleListMarker {
  const advances: AdvancedListMarker[] = [];
  // The mark of a paragraph that was a list before a pending change is the
  // mark it has now: a former list states no language of its own.
  const language = paragraphMarkLanguage(attrs);
  const advance = (
    counterAttrs: ParagraphAttrs,
    stream: ListCounterStream,
  ): AdvancedListMarker => {
    const counterState = streams[stream];
    const advanced = {
      marker: advanceListMarker(counterAttrs, counterState, language),
      counterAttrs,
      counterState,
      stream,
      language,
    };
    advances.push(advanced);
    return advanced;
  };
  const previous = previousListAttrs(attrs);
  if (attrs.pPrMark?.kind === "del") {
    const visible = advance(previous ?? attrs, "original");
    return { ...visible, advances };
  }
  const final = advance(attrs, "final");
  const original =
    attrs.pPrMark?.kind === "ins"
      ? undefined
      : advance(previous ?? attrs, "original");
  const finalNumbering = effectiveParagraphNumbering(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  );
  const finalUnnumbered =
    attrs.numPr === undefined && finalNumbering.kind === "none";
  const previousNumbering =
    previous === null
      ? undefined
      : effectiveParagraphNumbering(
          paragraphNumberingSourcesFromBoundary({
            numPr: previous.numPr,
            numPrFromStyle: previous.numPrFromStyle,
          }),
        );
  const keepsOriginalMarker =
    previous?.numPr?.kind === "reference" ||
    (attrs._propertyChanges?.at(0)?.resolvesWith !== undefined &&
      previousNumbering?.kind === "reference");
  const visible =
    finalUnnumbered &&
    final.marker === null &&
    original &&
    original.marker !== null &&
    keepsOriginalMarker
      ? original
      : final;
  return { ...visible, advances };
}

export function formatCounter(
  value: number,
  format: CounterFormat | undefined,
): string {
  return formatOoxmlCounter(value, format);
}

function getLastListCounters(state: ListCounterState): number[] | undefined {
  return state.lastAdvancedNumId === undefined
    ? undefined
    : state.counters.get(state.lastAdvancedNumId);
}

function formatNumberedMarker(counters: number[], level: number): string {
  const parts: number[] = [];
  for (let index = 0; index <= level; index += 1) {
    const value = counters[index] ?? 0;
    if (!Number.isFinite(value) || value <= 0) {
      break;
    }
    parts.push(value);
  }
  return parts.length === 0 ? "1." : `${parts.join(".")}.`;
}

/**
 * Whether {@link advanceVisibleListMarker} / {@link advanceListMarker} may
 * read or mutate {@link ListCounterState} for `attrs`. Derived from the exact
 * branches of {@link advanceListMarker} (including the `numId === undefined`
 * `%`-template read of `lastAdvancedNumId` and `_propertyChanges` original-view
 * tracking) so any caller skipping list-independent blocks shares one truth.
 */
export function listMarkerMayTouchCounters(attrs: ParagraphAttrs): boolean {
  if (attrs._propertyChanges != null && attrs._propertyChanges.length > 0) {
    return true;
  }
  const renders = hasListRendering(attrs);
  if (!renders && (attrs.listNumFmt !== "none" || attrs.listIsBullet)) {
    return false;
  }
  const effectiveNumbering = effectiveParagraphNumbering(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  );
  const level = paragraphNumberingLevel(effectiveNumbering) ?? 0;
  if (!Number.isInteger(level) || level < 0 || level > MAX_LIST_LEVEL) {
    return false;
  }
  const numId = paragraphNumberingReferenceId(effectiveNumbering);
  if (numId === undefined) {
    const markerTemplate = attrs.listMarkerTemplate ?? attrs.listMarker;
    return Boolean(
      renders && !attrs.listIsBullet && markerTemplate?.includes("%"),
    );
  }
  return !attrs.listIsBullet;
}

/** The language a list number of the paragraph is written in. */
const paragraphMarkLanguage = (attrs: ParagraphAttrs): string | undefined =>
  markLanguage(
    attrs._originalFormatting?.runProperties,
    () => attrs.defaultTextFormatting?.language?.val,
  );

export function advanceListMarker(
  attrs: ParagraphAttrs,
  state: ListCounterState,
  language: string | undefined = paragraphMarkLanguage(attrs),
): string | null {
  // An invisible parent still starts a new group of subordinate clauses.
  const renders = hasListRendering(attrs);
  if (!renders && (attrs.listNumFmt !== "none" || attrs.listIsBullet)) {
    return null;
  }
  const markerTemplate = attrs.listMarkerTemplate ?? attrs.listMarker;
  const foldedMarkerSuffix = attrs.listFoldedMarkerSuffix ?? undefined;
  const effectiveNumbering = effectiveParagraphNumbering(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  );
  const level = paragraphNumberingLevel(effectiveNumbering) ?? 0;
  if (!Number.isInteger(level) || level < 0 || level > MAX_LIST_LEVEL) {
    return null;
  }
  const numId = paragraphNumberingReferenceId(effectiveNumbering);
  if (numId === undefined) {
    if (!renders) return null;
    let marker: string | null = null;
    if (markerTemplate?.includes("%") && !attrs.listIsBullet) {
      const counters = getLastListCounters(state);
      if (counters) {
        marker = resolveListTemplate({
          template: markerTemplate,
          counters,
          levelFormats: attrs.listLevelNumFmts,
          forceDecimal: attrs.listIsLegal,
          language: () => language,
        });
      }
    }
    return marker;
  }

  if (attrs.listIsBullet) {
    if (foldedMarkerSuffix !== undefined && attrs.listMarkerTemplate == null) {
      return attrs.listMarker ?? null;
    }
    const marker = convertBulletToUnicode(
      attrs.listMarkerTemplate ?? attrs.listMarker ?? "",
      bulletMarkerFontName(attrs.listMarkerFormatting),
    );
    return foldedMarkerSuffix === undefined
      ? marker
      : `${marker}\t${foldedMarkerSuffix}`;
  }

  const abstractNumId = attrs.listAbstractNumId;
  // The instances of one definition are one list: a paragraph counts on from
  // the last paragraph of the definition, whichever instance that one named.
  // Only an instance without a definition counts alone.
  const counters =
    (abstractNumId === undefined
      ? undefined
      : state.abstractCounters.get(abstractNumId)) ??
    state.counters.get(numId) ??
    Array.from({ length: 9 }, () => Number.NaN);
  // A level used before a paragraph of a level above it counts that level
  // at its start: every level above that no paragraph has counted yet, also
  // one skipped between two that have.
  for (let index = 0; index < level; index += 1) {
    if (!Number.isFinite(counters[index])) {
      counters[index] = attrs.listLevelStarts?.[index] ?? 1;
    }
  }

  const seenKey = `${numId}:${level}`;
  const firstEncounter = !state.seenLevels.has(seenKey);
  if (firstEncounter) {
    state.seenLevels.add(seenKey);
    if (attrs.listStartOverride != null) {
      counters[level] = attrs.listStartOverride - 1;
    }
  }
  if (!Number.isFinite(counters[level])) {
    counters[level] = (attrs.listLevelStarts?.[level] ?? 1) - 1;
  }

  counters[level] = (counters[level] ?? 0) + 1;
  for (let index = level + 1; index < counters.length; index += 1) {
    counters[index] = Number.NaN;
  }
  const childAdvances = attrs.listImplicitChildLevelAdvances ?? 0;
  if (childAdvances > 0 && level + 1 < counters.length) {
    const childCounter = counters[level + 1];
    counters[level + 1] =
      (childCounter === undefined || !Number.isFinite(childCounter)
        ? 0
        : childCounter) + childAdvances;
  }
  state.counters.set(numId, counters);
  state.lastAdvancedNumId = numId;
  if (abstractNumId !== undefined) {
    state.abstractCounters.set(abstractNumId, counters);
  }

  if (!renders) return null;
  const levelFormats =
    attrs.listLevelNumFmts ??
    (attrs.listNumFmt ? [attrs.listNumFmt] : undefined);
  if (
    markerTemplate?.includes("%") &&
    (foldedMarkerSuffix === undefined || attrs.listMarkerTemplate != null)
  ) {
    const marker = resolveListTemplate({
      template: markerTemplate,
      counters,
      levelFormats,
      forceDecimal: attrs.listIsLegal,
      language: () => language,
    });
    return foldedMarkerSuffix === undefined
      ? marker
      : `${marker}\t${foldedMarkerSuffix}`;
  }
  if (foldedMarkerSuffix !== undefined && attrs.listMarkerTemplate != null) {
    return `${attrs.listMarkerTemplate}\t${foldedMarkerSuffix}`;
  }
  if (attrs.listMarker) {
    return attrs.listMarker;
  }
  if (markerTemplate === "" || attrs.listMarker === "") {
    return "";
  }
  const levelFormat = levelFormats?.[level] ?? attrs.listNumFmt;
  if (levelFormat === "none") return "";
  return formatNumberedMarker(counters, level);
}
