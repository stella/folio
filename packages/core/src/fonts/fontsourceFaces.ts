import { bytesToDataUrl } from "../utils/base64";
import { cssString } from "../utils/cssString";
/**
 * Faces from the `@fontsource` packages, for a caller that measures and paints
 * without a browser's font stack: a PDF export, a server-rendered preview, a
 * paint harness.
 *
 * One table answers both consumers. The headless measurer and the PDF writer
 * load binaries through {@link FontsourceFaces.source}; a page painted by a
 * browser declares the same binaries through {@link FontsourceFaces.fontFaceCss},
 * each subset under the `unicode-range` `@fontsource` cut it with. Routing a
 * code point to one binary on both sides is what keeps the painted page the
 * page that was measured.
 *
 * A face's own subsets come first, then its fallbacks: the stand-in of its
 * generic (Lato's `@fontsource` cut lacks `č`; Arimo has it) and the symbol
 * faces of `FALLBACK_FAMILIES`. A code point resolves to the first binary
 * whose `cmap` maps it, in the measurer, the PDF writer and the browser alike,
 * so a character the face lacks paints from a face that has it, at the advance
 * it was measured at, instead of as `.notdef`.
 *
 * The module reads no files itself: the caller supplies
 * {@link FontsourceFiles.read}, so it runs wherever the bytes can be found (a
 * package's `node_modules`, a repository checkout, a fetch in a browser).
 */
import { FONT_MAPPING } from "../utils/fontLoader";
import { parseFontFamilyList, resolveFontFamily } from "../utils/fontResolver";
import { decodeText } from "../utils/textEncoding";
import {
  ARABIC_FALLBACK_FAMILY,
  BUNDLED_FAMILY_GENERICS,
  BUNDLED_WEIGHTS,
  type BundledFamily,
  bundledFontFilePath,
  FALLBACK_FAMILIES,
  FONTSOURCE_PACKAGES,
  GENERIC_STAND_INS,
  MEASURED_SUBSETS,
  type MeasuredSubset,
  UNICODE_RANGE_FILE,
} from "./bundledFonts";
import type {
  HeadlessFontRequest,
  HeadlessFontSource,
} from "./headlessMeasure";
import { parseSfnt, type SfntFont } from "./sfnt/parse";
import { toSfntBytes } from "./sfnt/woff";

/**
 * Where the face files come from: `null` when the family or file is absent.
 * Each family is a directory laid out like its `@fontsource` package;
 * `@stll/folio-fonts/node` reads the copies that package ships.
 */
export type FontsourceFiles = {
  /** Bytes of `<relativePath>` in the family directory `<packageName>`. */
  readonly read: (
    packageName: string,
    relativePath: string,
  ) => Uint8Array | null;
};

/**
 * The subsets served, in resolution priority: a code point two subsets cover
 * resolves to the earlier one on both sides.
 */
const SUBSET_PRIORITY = MEASURED_SUBSETS;

type ServedSubset = MeasuredSubset;

const [REGULAR_WEIGHT, BOLD_WEIGHT] = BUNDLED_WEIGHTS;

/** Each bundled family and the `@fontsource` package that ships it. */
export { FONTSOURCE_PACKAGES };

/** A CSS stack ends in a generic, so a generic must resolve to a bundled family too. */
const GENERIC_FAMILIES = GENERIC_STAND_INS;

const isBundledFamily = (name: string): name is BundledFamily =>
  Object.hasOwn(FONTSOURCE_PACKAGES, name);

const isGenericFamily = (name: string): name is keyof typeof GENERIC_FAMILIES =>
  Object.hasOwn(GENERIC_FAMILIES, name);

type ResolvedBundledFamily = {
  readonly bundledFamily: BundledFamily;
  readonly classification: "exact" | "mapped" | "fallback";
};

/** Every name a bundled family answers to: generics, mapped aliases, and bundled names. */
const familyIndexEntries = (): readonly (readonly [
  string,
  ResolvedBundledFamily,
])[] => {
  const entries: (readonly [string, ResolvedBundledFamily])[] = [];
  for (const [generic, bundledFamily] of Object.entries(GENERIC_FAMILIES)) {
    entries.push([generic, { bundledFamily, classification: "fallback" }]);
  }
  for (const [authored, mapped] of Object.entries(FONT_MAPPING)) {
    if (isBundledFamily(mapped)) {
      entries.push([
        authored.toLowerCase(),
        { bundledFamily: mapped, classification: "mapped" },
      ]);
      continue;
    }
    if (isGenericFamily(mapped)) {
      entries.push([
        authored.toLowerCase(),
        { bundledFamily: GENERIC_FAMILIES[mapped], classification: "fallback" },
      ]);
    }
  }
  for (const family of Object.keys(FONTSOURCE_PACKAGES)) {
    if (isBundledFamily(family)) {
      entries.push([
        family.toLowerCase(),
        { bundledFamily: family, classification: "exact" },
      ]);
    }
  }
  return entries;
};

const FAMILY_INDEX: ReadonlyMap<string, ResolvedBundledFamily> = new Map(
  familyIndexEntries(),
);

/** Every family name the faces answer to, in a stable order for the CSS. */
const bundledFamilyAliases = (): readonly string[] =>
  [
    ...Object.keys(FONTSOURCE_PACKAGES),
    ...Object.keys(FONT_MAPPING).filter((authored) =>
      FAMILY_INDEX.has(authored.toLowerCase()),
    ),
  ].sort((a, b) => a.localeCompare(b, "en"));

type FaceOptions = {
  family: string;
  weight: number;
  italic: boolean;
  script?: string;
  fallbacks?: readonly string[];
};

/**
 * One served binary of a face: one of its own subsets, declared under the
 * range `@fontsource` cut it with, or a fallback, declared under the code
 * points it serves that no earlier binary of the face maps.
 */
type FaceBinary =
  | {
      readonly kind: "subset";
      readonly subset: ServedSubset;
      readonly bytes: Uint8Array;
    }
  | { readonly kind: "fallback"; readonly bytes: Uint8Array };

/** Where a fallback's coverage is probed: planes 0 and 1 hold every code point a fallback face maps. */
const PROBED_CODE_POINTS = 0x2_00_00;

/** Ascending code points as maximal inclusive ranges. */
const rangesOf = (codePoints: readonly number[]): readonly CodePointRange[] => {
  const ranges: CodePointRange[] = [];
  let first = -1;
  let last = -1;
  for (const codePoint of codePoints) {
    if (codePoint === last + 1 && first !== -1) {
      last = codePoint;
      continue;
    }
    if (first !== -1) ranges.push([first, last]);
    first = codePoint;
    last = codePoint;
  }
  if (first !== -1) ranges.push([first, last]);
  return ranges;
};

const parseBinary = (bytes: Uint8Array): SfntFont | null => {
  const sfnt = toSfntBytes(bytes);
  if (sfnt.isErr()) return null;
  const font = parseSfnt(sfnt.value);
  return font.isErr() ? null : font.value;
};

const weightOf = (bold: boolean): number =>
  bold ? BOLD_WEIGHT : REGULAR_WEIGHT;

/** An inclusive `[first, last]` span of code points. */
type CodePointRange = readonly [number, number];

const RANGE_TOKEN_RE = /^U\+([0-9A-Fa-f]+)(?:-([0-9A-Fa-f]+))?$/u;

const parseRangeToken = (token: string): readonly CodePointRange[] => {
  const match = RANGE_TOKEN_RE.exec(token.trim());
  if (match === null) return [];
  const first = Number.parseInt(match[1] ?? "", 16);
  const last = match[2] === undefined ? first : Number.parseInt(match[2], 16);
  if (Number.isNaN(first) || Number.isNaN(last)) return [];
  const range: CodePointRange = [first, last];
  return [range];
};

const parseRangeList = (declared: string): readonly CodePointRange[] =>
  declared.split(",").flatMap(parseRangeToken);

const parseDeclaredRanges = (
  bytes: Uint8Array,
): ReadonlyMap<string, readonly CodePointRange[]> => {
  const ranges = new Map<string, readonly CodePointRange[]>();
  const parsed: unknown = JSON.parse(decodeText(bytes));
  if (typeof parsed !== "object" || parsed === null) return ranges;
  for (const [subset, declared] of Object.entries(parsed)) {
    if (typeof declared === "string") {
      ranges.set(subset, parseRangeList(declared));
    }
  }
  return ranges;
};

const withoutRange = (
  range: CodePointRange,
  [start, end]: CodePointRange,
): CodePointRange[] => {
  const [first, last] = range;
  if (end < first || start > last) return [range];
  const remainder: CodePointRange[] = [];
  if (start > first) remainder.push([first, start - 1]);
  if (end < last) remainder.push([end + 1, last]);
  return remainder;
};

/**
 * `subject` minus everything a higher-priority subset already serves. The
 * declared ranges overlap (`latin` and `latin-ext` both claim some combining
 * marks); cutting the overlap out of the lower-priority rule makes a browser,
 * which resolves an overlap by declaration order, agree with this table.
 */
const subtractRanges = (
  subject: readonly CodePointRange[],
  taken: readonly CodePointRange[],
): readonly CodePointRange[] => {
  let remaining = subject;
  for (const range of taken) {
    remaining = remaining.flatMap((candidate) =>
      withoutRange(candidate, range),
    );
  }
  return remaining;
};

const hex = (codePoint: number): string =>
  codePoint.toString(16).toUpperCase().padStart(4, "0");

const formatRangeList = (ranges: readonly CodePointRange[]): string =>
  ranges
    .map(([first, last]) =>
      first === last ? `U+${hex(first)}` : `U+${hex(first)}-${hex(last)}`,
    )
    .join(",");

export { cssString };

const FACE_VARIANTS = [
  { weight: REGULAR_WEIGHT, italic: false },
  { weight: REGULAR_WEIGHT, italic: true },
  { weight: BOLD_WEIGHT, italic: false },
  { weight: BOLD_WEIGHT, italic: true },
] as const;

/** The media type a `.woff` face is inlined under. */
const WOFF_MEDIA_TYPE = "font/woff";

type FontFaceRuleOptions = {
  readonly family: string;
  readonly dataUrl: string;
  readonly weight: number;
  readonly italic: boolean;
  readonly unicodeRange: readonly CodePointRange[];
};

const fontFaceRule = ({
  family,
  dataUrl,
  weight,
  italic,
  unicodeRange,
}: FontFaceRuleOptions) =>
  [
    "@font-face {",
    `  font-family: ${cssString(family)};`,
    `  src: url(${dataUrl}) format("woff");`,
    `  font-weight: ${String(weight)};`,
    `  font-style: ${italic ? "italic" : "normal"};`,
    `  unicode-range: ${formatRangeList(unicodeRange)};`,
    "  font-display: block;",
    "}",
  ].join("\n");

export type FontsourceFontFaceCssOptions = {
  /**
   * Families to declare beyond the names the faces answer to directly. Pass a
   * display list's own `fonts` families: a face reached through the fallback
   * chain has no rule of its own, and the page names it by its authored name.
   * Only these families carry the fallback faces' rules.
   */
  readonly families?: readonly string[];
};

export type FontsourcePreflightResult =
  | ResolvedBundledFamily
  | {
      readonly classification: "missing";
      readonly bundledFamily: null;
    };

export type FontsourceFaces = {
  /** Binaries for the headless measurer and the PDF writer. */
  readonly source: HeadlessFontSource;
  /**
   * Resolve a requested face variant and report the actual bundled family and
   * match classification, sharing the resolution and face cache with `source.load`.
   */
  readonly preflight: (
    request: HeadlessFontRequest,
  ) => FontsourcePreflightResult;
  /**
   * `@font-face` rules with the `.woff` bytes inlined as `data:` URLs, one
   * rule per served subset of each face and, for the requested families, one
   * per fallback, so a browser paints each code point from the binary that
   * was measured.
   */
  readonly fontFaceCss: (options?: FontsourceFontFaceCssOptions) => string;
};

/** The `@fontsource` faces, read through `files` and cached per face. */
export const createFontsourceFaces = (
  files: FontsourceFiles,
): FontsourceFaces => {
  const fileCache = new Map<string, Uint8Array | null>();
  const faceCache = new Map<string, readonly FaceBinary[]>();
  const rangeCache = new Map<
    string,
    ReadonlyMap<string, readonly CodePointRange[]>
  >();
  const dataUrlCache = new Map<Uint8Array, string>();
  const parsedCache = new Map<Uint8Array, SfntFont | null>();
  const coverageCache = new Map<Uint8Array, readonly number[]>();
  const fallbackRangeCache = new Map<
    string,
    ReadonlyMap<Uint8Array, readonly CodePointRange[]>
  >();

  /** One read per file, so a binary shared by several faces is one array. */
  const read = (packageName: string, relativePath: string) => {
    const key = `${packageName}/${relativePath}`;
    const cached = fileCache.get(key);
    if (cached !== undefined) return cached;
    const bytes = files.read(packageName, relativePath);
    fileCache.set(key, bytes);
    return bytes;
  };

  const readWoff = (
    packageName: string,
    subset: string,
    weight: number,
    style: "normal" | "italic",
  ) =>
    read(
      packageName,
      bundledFontFilePath({
        packageName,
        subset,
        weight,
        style,
        format: "woff",
      }),
    );

  const subsetBinaries = (
    packageName: string,
    weight: number,
    style: "normal" | "italic",
  ): readonly FaceBinary[] =>
    SUBSET_PRIORITY.flatMap((subset): FaceBinary[] => {
      const bytes = readWoff(packageName, subset, weight, style);
      return bytes === null ? [] : [{ kind: "subset", subset, bytes }];
    });

  /**
   * What a face falls back to: its generic's stand-in in the same weight and
   * style, the Arabic fallback face ahead of math/symbol faces (and ahead of
   * the Latin stand-in when the run's script is Arabic), and each symbol face,
   * which ships its regular upright only.
   */
  const fallbackBinaries = (
    bundled: BundledFamily,
    weight: number,
    style: "normal" | "italic",
    script?: string,
  ): readonly FaceBinary[] => {
    const standIn = GENERIC_STAND_INS[BUNDLED_FAMILY_GENERICS[bundled]];
    const text =
      standIn === bundled
        ? []
        : subsetBinaries(FONTSOURCE_PACKAGES[standIn], weight, style);
    const arabicPackage = FONTSOURCE_PACKAGES[ARABIC_FALLBACK_FAMILY];
    const arabicBytes =
      bundled === ARABIC_FALLBACK_FAMILY
        ? null
        : (readWoff(arabicPackage, "arabic", weight, style) ??
          readWoff(arabicPackage, "arabic", REGULAR_WEIGHT, "normal"));
    const arabic = arabicBytes === null ? [] : [arabicBytes];
    const symbols = Object.values(FALLBACK_FAMILIES).flatMap(
      ({ packageName, subset }) => {
        const bytes = readWoff(packageName, subset, REGULAR_WEIGHT, "normal");
        return bytes === null ? [] : [bytes];
      },
    );
    const ordered =
      script === "Arab"
        ? [...arabic, ...text.map(({ bytes }) => bytes), ...symbols]
        : [...text.map(({ bytes }) => bytes), ...arabic, ...symbols];
    return ordered.map((bytes): FaceBinary => ({ kind: "fallback", bytes }));
  };

  /**
   * The bundled family a requested name resolves to: directly, or through the
   * same fallback chain the editor's font resolver walks.
   */
  const resolveFamily = (
    family: string,
    fallbacks?: readonly string[],
  ): ResolvedBundledFamily | null => {
    const key = family.trim().toLowerCase();
    const direct = FAMILY_INDEX.get(key);
    // A mapped family is a substitute. When the resolver explicitly puts
    // it in the stack, honor any authored alternate ahead of it. Exact
    // faces and callers supplying only a backup list retain precedence.
    if (direct?.classification === "mapped" && fallbacks) {
      const substitute = direct.bundledFamily.toLowerCase();
      const position = fallbacks.findIndex(
        (name) => name.trim().toLowerCase() === substitute,
      );
      for (const name of position > 0 ? fallbacks.slice(0, position) : []) {
        const earlier = FAMILY_INDEX.get(name.trim().toLowerCase());
        if (
          earlier &&
          earlier.classification !== "fallback" &&
          earlier.bundledFamily !== direct.bundledFamily
        ) {
          return {
            bundledFamily: earlier.bundledFamily,
            classification: "fallback",
          };
        }
      }
    }
    if (direct !== undefined) return direct;
    for (const candidate of fallbacks ?? []) {
      const match = FAMILY_INDEX.get(candidate.trim().toLowerCase());
      if (match)
        return {
          bundledFamily: match.bundledFamily,
          classification: "fallback",
        };
    }
    for (const candidate of parseFontFamilyList(
      resolveFontFamily(family).cssFallback,
    )) {
      const resolved = FAMILY_INDEX.get(candidate.trim().toLowerCase());
      if (resolved !== undefined) {
        return {
          bundledFamily: resolved.bundledFamily,
          classification: "fallback",
        };
      }
    }
    return null;
  };

  const resolveFace = ({
    family,
    weight,
    italic,
    script,
    fallbacks,
  }: FaceOptions): {
    readonly resolved: ResolvedBundledFamily | null;
    readonly binaries: readonly FaceBinary[];
  } => {
    const resolved = resolveFamily(family, fallbacks);
    if (resolved === null) {
      return { resolved: null, binaries: [] };
    }
    const { bundledFamily } = resolved;
    const packageName = FONTSOURCE_PACKAGES[bundledFamily];
    const style = italic ? "italic" : "normal";
    const key = `${packageName}|${String(weight)}|${style}|${script === "Arab" ? "Arab" : ""}`;
    const cached = faceCache.get(key);
    if (cached !== undefined) {
      return { resolved, binaries: cached };
    }
    const own = subsetBinaries(packageName, weight, style);
    // A face with no file of its own is a substitution the caller reports,
    // not a face made of fallbacks.
    const binaries =
      own.length === 0
        ? []
        : [...own, ...fallbackBinaries(bundledFamily, weight, style, script)];
    faceCache.set(key, binaries);
    return { resolved, binaries };
  };

  const faceOptionsOf = ({
    family,
    bold,
    italic,
    script,
    fallbacks,
  }: HeadlessFontRequest): FaceOptions => ({
    family,
    weight: weightOf(bold),
    italic,
    ...(script === undefined ? {} : { script }),
    ...(fallbacks === undefined ? {} : { fallbacks }),
  });

  const declaredRanges = (packageName: string) => {
    const cached = rangeCache.get(packageName);
    if (cached !== undefined) return cached;
    const bytes = read(packageName, UNICODE_RANGE_FILE);
    const ranges =
      bytes === null
        ? new Map<string, readonly CodePointRange[]>()
        : parseDeclaredRanges(bytes);
    rangeCache.set(packageName, ranges);
    return ranges;
  };

  const dataUrlOf = (bytes: Uint8Array): string => {
    const cached = dataUrlCache.get(bytes);
    if (cached !== undefined) return cached;
    const encoded = bytesToDataUrl(bytes, WOFF_MEDIA_TYPE);
    dataUrlCache.set(bytes, encoded);
    return encoded;
  };

  const parsed = (bytes: Uint8Array): SfntFont | null => {
    if (parsedCache.has(bytes)) return parsedCache.get(bytes) ?? null;
    const font = parseBinary(bytes);
    parsedCache.set(bytes, font);
    return font;
  };

  /** Every code point a binary's `cmap` maps, ascending. */
  const coverage = (bytes: Uint8Array): readonly number[] => {
    const cached = coverageCache.get(bytes);
    if (cached !== undefined) return cached;
    const font = parsed(bytes);
    const mapped: number[] = [];
    if (font !== null) {
      for (let codePoint = 0; codePoint < PROBED_CODE_POINTS; codePoint++) {
        if (font.glyphIdFor(codePoint) !== 0) mapped.push(codePoint);
      }
    }
    coverageCache.set(bytes, mapped);
    return mapped;
  };

  /**
   * The range each fallback of a face is declared under: the code points it
   * maps that no earlier binary of the face does, which is exactly what the
   * measurer and the PDF writer take from it. A declared range of an earlier
   * subset may claim one of them (`latin` claims all of U+2000-206F, the cut
   * lacks `‡`); a browser that finds no glyph there continues to the next
   * rule that covers the code point, which is this one.
   */
  const fallbackRanges = (binaries: readonly FaceBinary[], key: string) => {
    const cached = fallbackRangeCache.get(key);
    if (cached !== undefined) return cached;
    const ranges = new Map<Uint8Array, readonly CodePointRange[]>();
    const earlier: SfntFont[] = [];
    for (const binary of binaries) {
      if (binary.kind === "fallback") {
        ranges.set(
          binary.bytes,
          rangesOf(
            coverage(binary.bytes).filter((codePoint) =>
              earlier.every((font) => font.glyphIdFor(codePoint) === 0),
            ),
          ),
        );
      }
      const font = parsed(binary.bytes);
      if (font !== null) earlier.push(font);
    }
    fallbackRangeCache.set(key, ranges);
    return ranges;
  };

  /**
   * The rules for one variant of one family name. A subset whose range a
   * higher-priority subset already serves, or that `unicode.json` does not
   * describe, is not declared: a rule with no `unicode-range` would cover
   * every code point. Fallbacks are declared only when `withFallbacks` asks:
   * each repeats a symbol face's bytes, so a page declares them for the
   * families it paints, not every name a face answers to.
   */
  const variantRules = ({
    family,
    weight,
    italic,
    withFallbacks,
  }: FaceOptions & { withFallbacks: boolean }): readonly string[] => {
    const { resolved, binaries } = resolveFace({ family, weight, italic });
    if (resolved === null) return [];
    const packageName = FONTSOURCE_PACKAGES[resolved.bundledFamily];
    const ranges = declaredRanges(packageName);
    const rules: string[] = [];
    const taken: CodePointRange[] = [];
    for (const binary of binaries) {
      if (binary.kind === "fallback" && !withFallbacks) continue;
      const unicodeRange =
        binary.kind === "subset"
          ? subtractRanges(ranges.get(binary.subset) ?? [], taken)
          : (fallbackRanges(
              binaries,
              `${packageName}|${String(weight)}|${String(italic)}`,
            ).get(binary.bytes) ?? []);
      if (unicodeRange.length === 0) continue;
      rules.push(
        fontFaceRule({
          family,
          dataUrl: dataUrlOf(binary.bytes),
          weight,
          italic,
          unicodeRange,
        }),
      );
      if (binary.kind === "subset") taken.push(...unicodeRange);
    }
    return rules;
  };

  return {
    // A face with no file returns an empty list rather than a stand-in: the
    // measurer records the substitution and the caller reports it.
    source: {
      load: (request: HeadlessFontRequest) =>
        resolveFace(faceOptionsOf(request)).binaries.map(({ bytes }) => bytes),
    },
    preflight: (request: HeadlessFontRequest): FontsourcePreflightResult => {
      const { resolved, binaries } = resolveFace(faceOptionsOf(request));
      if (resolved === null || binaries.length === 0) {
        return { classification: "missing", bundledFamily: null };
      }
      return {
        classification: resolved.classification,
        bundledFamily: resolved.bundledFamily,
      };
    },
    fontFaceCss: (options = {}) => {
      const declared = new Map<
        string,
        { family: string; withFallbacks: boolean }
      >();
      for (const family of bundledFamilyAliases()) {
        declared.set(family.trim().toLowerCase(), {
          family: family.trim(),
          withFallbacks: false,
        });
      }
      for (const family of options.families ?? []) {
        declared.set(family.trim().toLowerCase(), {
          family: family.trim(),
          withFallbacks: true,
        });
      }
      return [...declared.values()]
        .flatMap(({ family, withFallbacks }) =>
          FACE_VARIANTS.flatMap(({ weight, italic }) =>
            variantRules({ family, weight, italic, withFallbacks }),
          ),
        )
        .join("\n");
    },
  };
};
