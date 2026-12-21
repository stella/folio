/**
 * Measurement Cache
 *
 * LRU cache for text width measurements and paragraph layout results.
 * Improves performance by avoiding repeated measurements of identical content.
 */

import { panic } from "better-result";

import {
  type DocumentFontFacts,
  documentFontFactsCacheIdentity,
} from "../../fonts/documentFontFacts";
import { embeddedFontFingerprint } from "../../fonts/embeddedFontFingerprint";
import { contentHash128 } from "../../utils/contentHash128";
import type {
  ImageRun,
  ParagraphAttrs,
  ParagraphBlock,
  ParagraphMeasure,
  Run,
} from "../types";
import { getLineBreakProviderGeneration } from "./lineBreakProvider";
import { clearFontResolvedCache } from "./measureHelpers";
import { memoizedParagraphKey } from "./paragraphKeyMemo";
import { forgetTableMeasures } from "./tableMeasureMemo";

// =============================================================================
// TEXT WIDTH CACHE
// =============================================================================

type TextWidthGroup = {
  font: string;
  letterSpacing: number;
  entries: Map<string, TextWidthEntry>;
};

type TextWidthEntry = {
  group: TextWidthGroup;
  text: string;
  hitsSinceRefresh: number;
  width: number;
};

/**
 * Default max entries for text width cache
 * Large documents (30+ pages) can generate 20,000+ unique text measurements.
 * A generous default avoids cache thrashing on big docs.
 */
const DEFAULT_TEXT_CACHE_SIZE = 20_000;
// Refresh recency in batches. Moving a Map entry on every hit costs two
// mutations; frequently reused measurements remain protected without paying
// that bookkeeping on every line-break probe.
const TEXT_CACHE_REFRESH_AFTER_HITS = 16;

/**
 * Current max size for text width cache
 */
let textCacheMaxSize = DEFAULT_TEXT_CACHE_SIZE;

// A single eviction order bounds the whole cache even on mixed-font pages.
const textWidthCache = new Set<TextWidthEntry>();
const widthGroups = new Map<number, Map<string, TextWidthGroup>>();
let textWidthCacheGeneration = 0;

function evictTextEntries(): void {
  while (textWidthCache.size > textCacheMaxSize) {
    const oldest = textWidthCache.values().next().value;
    if (oldest === undefined) {
      panic("A full text width cache must have an oldest entry.");
    }
    textWidthCache.delete(oldest);
    const { group, text } = oldest;
    group.entries.delete(text);
    if (group.entries.size === 0) {
      const fonts = widthGroups.get(group.letterSpacing);
      if (!fonts || !fonts.delete(group.font)) {
        panic("A retained text width must belong to a font group.");
      }
      if (fonts.size === 0) widthGroups.delete(group.letterSpacing);
    }
  }
}

/**
 * Get cached text width or return undefined
 */
export function getCachedTextWidth(
  text: string,
  font: string,
  letterSpacing: number = 0,
): number | undefined {
  const entry = widthGroups.get(letterSpacing)?.get(font)?.entries.get(text);

  if (entry !== undefined) {
    entry.hitsSinceRefresh += 1;
    if (entry.hitsSinceRefresh >= TEXT_CACHE_REFRESH_AFTER_HITS) {
      entry.hitsSinceRefresh = 0;
      textWidthCache.delete(entry);
      textWidthCache.add(entry);
    }
    return entry.width;
  }

  return undefined;
}

/**
 * Store text width in cache
 */
export function setCachedTextWidth(
  text: string,
  font: string,
  letterSpacing: number,
  width: number,
): void {
  let fonts = widthGroups.get(letterSpacing);
  if (!fonts) {
    fonts = new Map();
    widthGroups.set(letterSpacing, fonts);
  }
  let group = fonts.get(font);
  if (!group) {
    group = { font, letterSpacing, entries: new Map() };
    fonts.set(font, group);
  }
  const existing = group.entries.get(text);
  if (existing) {
    existing.width = width;
    existing.hitsSinceRefresh = 0;
    return;
  }
  const entry = { group, text, hitsSinceRefresh: 0, width };
  group.entries.set(text, entry);
  textWidthCache.add(entry);
  if (textWidthCache.size > textCacheMaxSize) {
    evictTextEntries();
  }
}

/**
 * Clear the text width cache
 */
export function clearTextWidthCache(): void {
  widthGroups.clear();
  textWidthCache.clear();
  textWidthCacheGeneration += 1;
}

/**
 * Monotonic generation used by async measurement workers to drop
 * responses that were measured before a cache reset.
 */
export function getTextWidthCacheGeneration(): number {
  return textWidthCacheGeneration;
}

/**
 * Set the maximum size of the text width cache
 */
export function setTextCacheSize(size: number): void {
  if (!Number.isFinite(size) || size <= 0) {
    return;
  }
  textCacheMaxSize = size;
  evictTextEntries();
}

/**
 * Get current text width cache size
 */
export function getTextCacheSize(): number {
  return textWidthCache.size;
}

// =============================================================================
// FONT METRICS CACHE
// =============================================================================

/**
 * Cached font metrics entry
 */
type FontMetricsEntry = {
  ascent: number;
  descent: number;
  fontBoxAscent: number;
  fontBoxDescent: number;
  lineHeight: number;
  singleLineRatio: number;
};

/**
 * Default max entries for font metrics cache
 */
const DEFAULT_FONT_CACHE_SIZE = 1000;

/**
 * Current max size for font metrics cache
 */
let fontCacheMaxSize = DEFAULT_FONT_CACHE_SIZE;

/**
 * LRU cache for font metrics
 * Key format: "fontFamily|fontSize|bold|italic|fontVariant"
 */
const fontMetricsCache = new Map<string, FontMetricsEntry>();

/**
 * Create a cache key for font metrics lookup
 */
function makeFontKey(
  fontFamily: string,
  fontSize: number,
  bold: boolean = false,
  italic: boolean = false,
  fontVariant?: string,
): string {
  return `${fontFamily}|${fontSize}|${bold}|${italic}|${fontVariant ?? ""}`;
}

/**
 * Evict oldest entries if font cache exceeds max size
 */
function evictFontEntries(): void {
  while (fontMetricsCache.size > fontCacheMaxSize) {
    const oldestKey = fontMetricsCache.keys().next().value;
    if (oldestKey === undefined) {
      break;
    }
    fontMetricsCache.delete(oldestKey);
  }
}

/**
 * Get cached font metrics or return undefined
 */
export function getCachedFontMetrics(
  fontFamily: string,
  fontSize: number,
  bold: boolean = false,
  italic: boolean = false,
  fontVariant?: string,
): FontMetricsEntry | undefined {
  const key = makeFontKey(fontFamily, fontSize, bold, italic, fontVariant);
  const entry = fontMetricsCache.get(key);

  if (entry !== undefined) {
    // Refresh LRU
    fontMetricsCache.delete(key);
    fontMetricsCache.set(key, entry);
    return entry;
  }

  return undefined;
}

/**
 * Store font metrics in cache
 */
export function setCachedFontMetrics(
  fontFamily: string,
  fontSize: number,
  bold: boolean,
  italic: boolean,
  metrics: FontMetricsEntry,
  fontVariant?: string,
): void {
  const key = makeFontKey(fontFamily, fontSize, bold, italic, fontVariant);
  fontMetricsCache.set(key, metrics);
  evictFontEntries();
}

/**
 * Clear the font metrics cache
 */
export function clearFontMetricsCache(): void {
  fontMetricsCache.clear();
}

/**
 * Set the maximum size of the font metrics cache
 */
export function setFontCacheSize(size: number): void {
  if (!Number.isFinite(size) || size <= 0) {
    return;
  }
  fontCacheMaxSize = size;
  evictFontEntries();
}

/**
 * Get current font metrics cache size
 */
export function getFontCacheSize(): number {
  return fontMetricsCache.size;
}

// =============================================================================
// PARAGRAPH MEASURE CACHE
// =============================================================================

/**
 * Cached paragraph measurement entry
 */
type ParagraphMeasureEntry = {
  measure: ParagraphMeasure;
  maxWidth: number;
  bytes: number;
};

/** What an entry keeps besides its lines: its key, itself and its measure. */
const PARAGRAPH_ENTRY_BYTES = 256;
/** What a measured line keeps, its optional fields included. */
const MEASURED_LINE_BYTES = 192;

/**
 * Default max entries for paragraph measure cache
 * Large documents can have 500+ unique paragraphs.
 */
const DEFAULT_PARAGRAPH_CACHE_SIZE = 5000;
const MAX_PARAGRAPH_CACHE_BYTES = 16 * 1024 * 1024;

/**
 * Current max size for paragraph measure cache
 */
let paragraphCacheMaxSize = DEFAULT_PARAGRAPH_CACHE_SIZE;

/**
 * LRU cache for paragraph measurements, keyed by `hashParagraphBlock`: a key
 * keeps none of the paragraph's text.
 */
const paragraphMeasureCache = new Map<string, ParagraphMeasureEntry>();
let paragraphCacheBytes = 0;

type ImageMeasureCacheField =
  | "kind"
  | "baselineOffsetPx"
  | "width"
  | "height"
  | "transform"
  | "wrapType"
  | "displayMode"
  | "distTop"
  | "distBottom"
  | "exactLineHeight"
  | "position";

type ImageIgnoredCacheField =
  | "src"
  // A preview occupies the extent the drawing declares, the same as any other
  // image source, so what it looks like cannot change a measurement.
  | "preview"
  | "alt"
  | "opacity"
  | "brightness"
  | "contrast"
  | "layoutInCell"
  | "cssFloat"
  | "distLeft"
  | "distRight"
  | "cropTop"
  | "cropRight"
  | "cropBottom"
  | "cropLeft"
  | "borderWidth"
  | "borderColor"
  | "borderStyle"
  | "isInsertion"
  | "isDeletion"
  | "changeAuthor"
  | "changeDate"
  | "changeRevisionId"
  | "pmStart"
  | "pmEnd";

type ClassifiedImageCacheField =
  ImageMeasureCacheField | ImageIgnoredCacheField;
type ExhaustivelyClassifiedImageRun = [
  Exclude<keyof ImageRun, ClassifiedImageCacheField>,
  Exclude<ClassifiedImageCacheField, keyof ImageRun>,
] extends [never, never]
  ? ImageRun
  : never;

/** Keep image payloads bounded while classifying every field as measured or intentionally ignored. */
const imageMeasureCacheInput = (run: ExhaustivelyClassifiedImageRun) => ({
  kind: run.kind,
  baselineOffsetPx: run.baselineOffsetPx,
  width: run.width,
  height: run.height,
  transform: run.transform,
  wrapType: run.wrapType,
  displayMode: run.displayMode,
  distTop: run.distTop,
  distBottom: run.distBottom,
  exactLineHeight: run.exactLineHeight,
  positioned: run.position !== undefined,
});

type FontContextRef = (
  families: ReadonlyMap<string, string> | undefined,
) => number | undefined;

type DocumentFontContextRef = (
  facts: DocumentFontFacts | undefined,
) => number | undefined;

/**
 * The fields of a run that say where it stands in the editor document. A
 * measurement never reads them (a field reads its resolved value by
 * position, and a paragraph with fields is not cached while values are
 * resolved), so an edit that shifts the paragraphs after it leaves their
 * measurements cached.
 */
type RunPositionField = "pmStart" | "pmEnd";

/** A cache input naming no position: one that names a position does not compile. */
const positionFree = <T extends object>(
  input: T & { [field in RunPositionField]?: never },
): T => input;

const runMeasureCacheInput = (
  run: Run,
  fontContextRef: FontContextRef,
  documentFontContextRef: DocumentFontContextRef,
): object => {
  switch (run.kind) {
    case "text":
    case "tab":
    case "renderedPageBreak":
    case "field":
    case "math": {
      const {
        embeddedFontFamilyMap,
        documentFontFacts,
        pmStart: _pmStart,
        pmEnd: _pmEnd,
        ...formatting
      } = run;
      return positionFree({
        ...formatting,
        embeddedFontFamilies: fontContextRef(embeddedFontFamilyMap),
        documentFontFacts: documentFontContextRef(documentFontFacts),
      });
    }
    case "lineBreak": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...lineBreak } = run;
      return positionFree(lineBreak);
    }
    case "image":
      return positionFree(imageMeasureCacheInput(run));
    default: {
      const exhaustive: never = run;
      return exhaustive;
    }
  }
};

const paragraphAttrsMeasureCacheInput = (
  attrs: ParagraphAttrs | undefined,
  fontContextRef: FontContextRef,
  documentFontContextRef: DocumentFontContextRef,
) => {
  if (attrs === undefined) return undefined;

  const { snapToGrid, embeddedFontFamilyMap, documentFontFacts, ...rest } =
    attrs;
  const measurementAttrs = {
    ...rest,
    embeddedFontFamilies: fontContextRef(embeddedFontFamilyMap),
    documentFontFacts: documentFontContextRef(documentFontFacts),
  };
  if (measurementAttrs.documentGridLinePitch === undefined) {
    return measurementAttrs;
  }
  return { ...measurementAttrs, snapToGrid: snapToGrid !== false };
};

/**
 * The cache key of a paragraph: the 128-bit hash of its complete, semantically
 * normalized measurement contract (`serializeParagraphBlock`), so paragraphs
 * that measure alike share a key that holds none of their text.
 */
export function hashParagraphBlock(block: ParagraphBlock): string {
  return memoizedParagraphKey(
    block,
    getLineBreakProviderGeneration(),
    paragraphKeyOf,
  );
}

const paragraphKeyOf = (block: ParagraphBlock): string =>
  contentHash128(serializeParagraphBlock(block));

/** The measurement contract `hashParagraphBlock` hashes. */
export function serializeParagraphBlock(block: ParagraphBlock): string {
  // Each distinct map appears once in the paragraph key; every run carries
  // a small local reference instead of duplicating all embedded families.
  const fontContexts: string[] = [];
  const contextRefs = new Map<string, number>();
  const documentFontContexts: string[] = [];
  const documentContextRefs = new Map<string, number>();
  const fontContextRef: FontContextRef = (families) => {
    if (!families) return undefined;
    const fingerprint = embeddedFontFingerprint(families);
    const existing = contextRefs.get(fingerprint);
    if (existing !== undefined) return existing;
    const index = fontContexts.length;
    contextRefs.set(fingerprint, index);
    fontContexts.push(fingerprint);
    return index;
  };
  const documentFontContextRef: DocumentFontContextRef = (facts) => {
    const identity = documentFontFactsCacheIdentity(facts);
    if (identity === undefined) return undefined;
    const existing = documentContextRefs.get(identity);
    if (existing !== undefined) return existing;
    const index = documentFontContexts.length;
    documentContextRefs.set(identity, index);
    documentFontContexts.push(identity);
    return index;
  };
  const attrs = paragraphAttrsMeasureCacheInput(
    block.attrs,
    fontContextRef,
    documentFontContextRef,
  );
  const runs = block.runs.map((run) =>
    runMeasureCacheInput(run, fontContextRef, documentFontContextRef),
  );
  return JSON.stringify({
    lineBreakProviderGeneration: getLineBreakProviderGeneration(),
    attrs,
    runs,
    fontContexts,
    documentFontContexts,
  });
}

/**
 * Evict oldest entries if paragraph cache exceeds max size
 */
function evictParagraphEntries(): void {
  while (
    paragraphMeasureCache.size > paragraphCacheMaxSize ||
    paragraphCacheBytes > MAX_PARAGRAPH_CACHE_BYTES
  ) {
    const oldest = paragraphMeasureCache.entries().next().value;
    if (oldest === undefined) {
      panic("Paragraph cache byte accounting must match retained entries.");
    }
    const [oldestKey, entry] = oldest;
    paragraphMeasureCache.delete(oldestKey);
    paragraphCacheBytes -= entry.bytes;
  }
}

/**
 * Get cached paragraph measurement or return undefined
 */
export function getCachedParagraphMeasure(
  block: ParagraphBlock,
  maxWidth: number,
): ParagraphMeasure | undefined {
  const key = hashParagraphBlock(block);
  const entry = paragraphMeasureCache.get(key);

  if (entry !== undefined && entry.maxWidth === maxWidth) {
    // Refresh LRU
    paragraphMeasureCache.delete(key);
    paragraphMeasureCache.set(key, entry);
    return entry.measure;
  }

  return undefined;
}

/**
 * Store paragraph measurement in cache
 */
export function setCachedParagraphMeasure(
  block: ParagraphBlock,
  maxWidth: number,
  measure: ParagraphMeasure,
): void {
  const key = hashParagraphBlock(block);
  const bytes =
    PARAGRAPH_ENTRY_BYTES + measure.lines.length * MEASURED_LINE_BYTES;
  const previous = paragraphMeasureCache.get(key);
  if (previous !== undefined) {
    paragraphMeasureCache.delete(key);
    paragraphCacheBytes -= previous.bytes;
  }
  if (bytes > MAX_PARAGRAPH_CACHE_BYTES) return;
  paragraphMeasureCache.set(key, { measure, maxWidth, bytes });
  paragraphCacheBytes += bytes;
  evictParagraphEntries();
}

/**
 * Clear the paragraph measure cache
 */
export function clearParagraphMeasureCache(): void {
  paragraphMeasureCache.clear();
  paragraphCacheBytes = 0;
  // A table's measure is built from its paragraphs' measures.
  forgetTableMeasures();
}

/**
 * Set the maximum size of the paragraph measure cache
 */
export function setParagraphCacheSize(size: number): void {
  if (!Number.isFinite(size) || size <= 0) {
    return;
  }
  paragraphCacheMaxSize = size;
  evictParagraphEntries();
}

/**
 * Get current paragraph measure cache size
 */
export function getParagraphCacheSize(): number {
  return paragraphMeasureCache.size;
}

// =============================================================================
// GLOBAL CACHE MANAGEMENT
// =============================================================================

/**
 * The font set (a `readFontSetSignature` value) every cached measurement was
 * taken in; `null` once the caches are cleared and before anything measures.
 */
let cachedFontSet: string | null = null;

/**
 * Clear all measurement caches
 * Call when fonts change, page width changes, or for testing
 */
export function clearAllCaches(): void {
  clearTextWidthCache();
  clearFontMetricsCache();
  clearParagraphMeasureCache();
  clearFontResolvedCache();
  cachedFontSet = null;
}

/**
 * Bind the caches to the font set the next measurements are taken in. When a
 * face has loaded (or been added or removed) since the cached entries were
 * measured, they are dropped: a width measured in a fallback cannot be served
 * once the face it stood in for is available. Entries measured before the
 * caches were first bound are dropped too: nothing records their font set.
 * Returns whether it cleared.
 */
export function syncMeasureCachesToFontSet(fontSet: string): boolean {
  if (cachedFontSet === fontSet) {
    return false;
  }
  clearAllCaches();
  cachedFontSet = fontSet;
  return true;
}

/**
 * Rename the font set the cached entries were measured in, without dropping
 * them: for a layout run that has just measured, whose signature now also
 * names the families it measured first. Only valid within the run that bound
 * the caches with {@link syncMeasureCachesToFontSet}, since no face can load
 * during a synchronous run.
 */
export function labelMeasureCachesFontSet(fontSet: string): void {
  cachedFontSet = fontSet;
}

/** Restores every cache's capacity to its default, as a fresh process has it. */
export function restoreDefaultCacheSizes(): void {
  setTextCacheSize(DEFAULT_TEXT_CACHE_SIZE);
  setFontCacheSize(DEFAULT_FONT_CACHE_SIZE);
  setParagraphCacheSize(DEFAULT_PARAGRAPH_CACHE_SIZE);
}

/**
 * Get total size of all caches
 */
export function getTotalCacheSize(): number {
  return getTextCacheSize() + getFontCacheSize() + getParagraphCacheSize();
}
