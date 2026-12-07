import { paragraphNumberingReference } from "@stll/docx-core/model";

import {
  createStyleResolver,
  type ResolvedParagraphStyle,
  type StyleResolver,
} from "../prosemirror/styles/styleResolver";
import type {
  ColorValue,
  ParagraphFormatting,
  RecordField,
  Style,
  StyleDefinitions,
  TextFormatting,
  Theme,
} from "../types/document";
import { type DeepReadonly, writableCopy } from "../types/documentModel";
import { canonicalJson } from "../utils/canonicalJson";
import { resolveColorToHex } from "../utils/colorResolver";
import { resolveThemeFont } from "../utils/fontResolver";

export type ImportReferencedStyleDefinitionsOptions = {
  sourceStyles: StyleDefinitions | undefined;
  destinationStyles: StyleDefinitions | undefined;
  sourceTheme: DeepReadonly<Theme> | undefined;
  destinationTheme: DeepReadonly<Theme> | undefined;
  referencedStyleIds: readonly string[];
  reservedStyleIds?: readonly string[];
  materializeDefaultParagraphStyle?: boolean;
  numberingReferenceMap?: ReadonlyMap<number, number>;
};

export type ImportReferencedStyleDefinitionsResult =
  | {
      status: "unchanged" | "imported";
      styles: StyleDefinitions | undefined;
      styleIdMap: ReadonlyMap<string, string>;
      importedStyleIds: readonly string[];
      defaultParagraphStyleId?: string;
      /** Referenced styles only the destination defines; their references are dropped. */
      clearedStyleIds?: ReadonlySet<string>;
    }
  | { status: "unalignable"; detail: string };

const styleDependencies = ({
  basedOn,
  link,
  next,
}: StyleDefinitions["styles"][number]) =>
  [basedOn, link, next].filter(
    (styleId): styleId is string => styleId !== undefined,
  );

/** Numbering resources in the same transitive closure the style importer owns. */
export const styleClosureNumberingReferences = (
  styles: StyleDefinitions | undefined,
  referencedStyleIds: readonly string[],
): { numId: number; level: number }[] => {
  const definitions = new Map(
    styles?.styles.map((style) => [style.styleId, style]),
  );
  const pending = [...referencedStyleIds];
  const seen = new Set<string>();
  const references: { numId: number; level: number }[] = [];
  while (pending.length > 0) {
    const id = pending.pop();
    if (id === undefined || seen.has(id)) continue;
    seen.add(id);
    const style = definitions.get(id);
    if (style === undefined) continue; // The importer reports missing closure definitions.
    const numbering = style.pPr?.numPr;
    if (numbering?.kind === "reference") {
      // OOXML defaults an omitted ilvl to zero within an existing reference.
      references.push({ numId: numbering.numId, level: numbering.ilvl ?? 0 });
    }
    pending.push(...styleDependencies(style));
  }
  return references;
};

const themesMatch = (
  sourceTheme: DeepReadonly<Theme> | undefined,
  destinationTheme: DeepReadonly<Theme> | undefined,
): boolean => canonicalJson(sourceTheme) === canonicalJson(destinationTheme);

const hasThemeReference = (value: unknown): boolean => {
  if (Array.isArray(value)) return value.some(hasThemeReference);
  if (typeof value !== "object" || value === null) return false;
  return Object.entries(value).some(
    ([key, nested]) =>
      key.toLowerCase().includes("theme") || hasThemeReference(nested),
  );
};

const materializeThemeColor = (
  color: DeepReadonly<ColorValue> | undefined,
  theme: DeepReadonly<Theme> | undefined,
): DeepReadonly<ColorValue> | undefined => {
  if (!color || !color.themeColor) return color;
  const rgb = resolveColorToHex(color, theme);
  if (!rgb) return undefined;
  const {
    themeColor: _themeColor,
    themeTint: _themeTint,
    themeShade: _themeShade,
    ...plain
  } = color;
  return { ...plain, rgb };
};

type ThemeFontSlot = "ascii" | "hAnsi" | "eastAsia" | "cs";

const languageForThemeFontSlot = ({
  formatting,
  slot,
}: {
  formatting: DeepReadonly<TextFormatting>;
  slot: ThemeFontSlot;
}): string | undefined => {
  if (slot === "eastAsia")
    return formatting.language?.eastAsia ?? formatting.language?.val;
  if (slot === "cs")
    return formatting.language?.bidi ?? formatting.language?.val;
  return formatting.language?.val;
};

const scriptForLanguage = (
  language: string | undefined,
): string | undefined => {
  if (!language || typeof Intl.Locale !== "function") return undefined;
  try {
    return new Intl.Locale(language).maximize().script;
  } catch {
    return undefined;
  }
};

const resolveThemeFontForFormatting = ({
  formatting,
  slot,
  theme,
  themeRef,
}: {
  formatting: DeepReadonly<TextFormatting>;
  slot: ThemeFontSlot;
  theme: DeepReadonly<Theme> | undefined;
  themeRef: string;
}): string | null => {
  const script = scriptForLanguage(
    languageForThemeFontSlot({ formatting, slot }),
  );
  const themeFont = themeRef.toLowerCase().startsWith("major")
    ? theme?.fontScheme?.majorFont
    : theme?.fontScheme?.minorFont;
  const scriptFont = script ? themeFont?.fonts?.[script] : undefined;
  return scriptFont || resolveThemeFont(themeRef, theme?.fontScheme);
};

type MaterializedTextFormattingResult =
  | { status: "ok"; formatting: DeepReadonly<TextFormatting> | undefined }
  | { status: "unalignable" };

const materializeThemeTextFormatting = (
  formatting: DeepReadonly<TextFormatting> | undefined,
  theme: DeepReadonly<Theme> | undefined,
  materializeThemeReferences: boolean,
): MaterializedTextFormattingResult => {
  if (!formatting) return { status: "ok", formatting };
  if (!materializeThemeReferences) return { status: "ok", formatting };
  if (hasThemeReference(formatting.shading)) return { status: "unalignable" };
  const color = materializeThemeColor(formatting.color, theme);
  if (formatting.color?.themeColor && !color) return { status: "unalignable" };
  const underlineColor = materializeThemeColor(
    formatting.underline?.color,
    theme,
  );
  if (formatting.underline?.color?.themeColor && !underlineColor) {
    return { status: "unalignable" };
  }
  const {
    asciiTheme: _asciiTheme,
    hAnsiTheme: _hAnsiTheme,
    eastAsiaTheme: _eastAsiaTheme,
    csTheme: _csTheme,
    ...fontFamily
  } = formatting.fontFamily ?? {};
  const themeFonts = formatting.fontFamily;
  const resolvedAscii = themeFonts?.asciiTheme
    ? resolveThemeFontForFormatting({
        formatting,
        slot: "ascii",
        theme,
        themeRef: themeFonts.asciiTheme,
      })
    : null;
  const resolvedHAnsi = themeFonts?.hAnsiTheme
    ? resolveThemeFontForFormatting({
        formatting,
        slot: "hAnsi",
        theme,
        themeRef: themeFonts.hAnsiTheme,
      })
    : null;
  const resolvedEastAsia = themeFonts?.eastAsiaTheme
    ? resolveThemeFontForFormatting({
        formatting,
        slot: "eastAsia",
        theme,
        themeRef: themeFonts.eastAsiaTheme,
      })
    : null;
  const resolvedCs = themeFonts?.csTheme
    ? resolveThemeFontForFormatting({
        formatting,
        slot: "cs",
        theme,
        themeRef: themeFonts.csTheme,
      })
    : null;
  if (
    (themeFonts?.asciiTheme && !resolvedAscii) ||
    (themeFonts?.hAnsiTheme && !resolvedHAnsi) ||
    (themeFonts?.eastAsiaTheme && !resolvedEastAsia) ||
    (themeFonts?.csTheme && !resolvedCs)
  ) {
    return { status: "unalignable" };
  }
  return {
    status: "ok",
    formatting: {
      ...formatting,
      ...(formatting.color && color && { color }),
      ...(formatting.underline && {
        underline: {
          ...formatting.underline,
          ...(underlineColor && { color: underlineColor }),
        },
      }),
      ...(formatting.fontFamily && {
        fontFamily: {
          ...fontFamily,
          ...(resolvedAscii && { ascii: resolvedAscii }),
          ...(resolvedHAnsi && { hAnsi: resolvedHAnsi }),
          ...(resolvedEastAsia && { eastAsia: resolvedEastAsia }),
          ...(resolvedCs && { cs: resolvedCs }),
        },
      }),
    },
  };
};

type MaterializedStyleResult =
  { status: "ok"; style: Style } | { status: "unalignable" };

type StyleLayersOptions = {
  resolver: StyleResolver;
  styleId: string;
  type: Style["type"];
};

/**
 * The formatting a style contributes where it applies. A paragraph style sits
 * directly on the document defaults, so what it contributes is the cascade
 * through them. A character style sits on the paragraph's own formatting and
 * a table style beneath the paragraph's style: either one carrying the
 * document defaults would restate them over a layer the result keeps from its
 * own context, so each contributes its own (inherited) chain alone.
 */
const styleLayersOf = ({
  resolver,
  styleId,
  type,
}: StyleLayersOptions): ResolvedParagraphStyle => {
  switch (type) {
    case "paragraph":
    case "numbering":
      return resolver.resolveParagraphStyle(styleId);
    case "character": {
      const runFormatting = resolver.getStyle(styleId)?.rPr;
      return runFormatting ? { runFormatting } : {};
    }
    case "table": {
      const style = resolver.getStyle(styleId);
      return {
        ...(style?.pPr && { paragraphFormatting: style.pPr }),
        ...(style?.rPr && { runFormatting: style.rPr }),
      };
    }
    default: {
      const unhandled: never = type;
      return unhandled;
    }
  }
};

const materializeEffectiveStyle = ({
  style,
  styles,
  destinationStyles,
  theme,
  materializeThemeReferences,
}: {
  style: Style;
  styles: StyleDefinitions;
  /** Its document defaults are all a style without `basedOn` resolves over. */
  destinationStyles: StyleDefinitions;
  theme: DeepReadonly<Theme> | undefined;
  materializeThemeReferences: boolean;
}): MaterializedStyleResult => {
  if (style.type === "numbering") return { status: "unalignable" };
  const resolved = styleLayersOf({
    resolver: createStyleResolver(styles),
    styleId: style.styleId,
    type: style.type,
  });
  if (
    materializeThemeReferences &&
    hasThemeReference(resolved.paragraphFormatting)
  ) {
    return { status: "unalignable" };
  }
  const runFormatting = materializeThemeTextFormatting(
    resolved.runFormatting,
    theme,
    materializeThemeReferences,
  );
  if (runFormatting.status === "unalignable") return runFormatting;
  const conditionalStyles: DeepReadonly<
    NonNullable<Style["tblStylePr"]>[number]
  >[] = [];
  for (const conditional of style.tblStylePr ?? []) {
    if (materializeThemeReferences && hasThemeReference(conditional.pPr)) {
      return { status: "unalignable" };
    }
    const conditionalRunFormatting = materializeThemeTextFormatting(
      conditional.rPr,
      theme,
      materializeThemeReferences,
    );
    if (conditionalRunFormatting.status === "unalignable")
      return { status: "unalignable" };
    conditionalStyles.push({
      ...conditional,
      ...(conditionalRunFormatting.formatting && {
        rPr: conditionalRunFormatting.formatting,
      }),
    });
  }
  const { basedOn: _basedOn, ...independent } = style;
  // The materialized style joins another package, so it owns its values
  // rather than sharing the source resolver's.
  const paragraphLevel = style.type === "paragraph" || style.type === "table";
  return {
    status: "ok",
    style: {
      ...writableCopy<Style>({
        ...independent,
        ...(style.tblStylePr && { tblStylePr: conditionalStyles }),
      }),
      ...formattingWithResets({
        source: {
          paragraph: paragraphLevel ? resolved.paragraphFormatting : undefined,
          run: runFormatting.formatting,
        },
        destination: resetBaseOf({ style, destinationStyles }),
      }),
    },
  };
};

/** How a style states a property's value when absent, or `null` where nothing does. */
type Resets<Formatting> = {
  readonly [Key in RecordField<Formatting>]-?:
    ((formatting: Formatting) => void) | null;
};

/**
 * What a style states to undo a default the destination's formatting context
 * has and the source's lacks: the property's meaning when absent, in OOXML
 * and in folio's layout alike. `null` where no value states that:
 *
 * - a toggle property (`w:b`, `w:caps`, ...) in a style combines with the
 *   other styles rather than overriding them (ECMA-376 17.7.3);
 * - absent fonts, sizes, languages and colours name the application default;
 * - `widowControl` is off when absent in OOXML but on in folio's layout;
 * - East Asian line breaking and alignment depend on language and direction;
 * - lists, borders, shading, tabs, frames and captured markup are structure,
 *   which no single value resets.
 */
const PARAGRAPH_RESETS = {
  alignment: null,
  bidi: (formatting) => {
    formatting.bidi = false;
  },
  kinsoku: null,
  autoSpaceDE: null,
  autoSpaceDN: null,
  overflowPunctuation: null,
  spaceBefore: (formatting) => {
    formatting.spaceBefore = 0;
  },
  spaceAfter: (formatting) => {
    formatting.spaceAfter = 0;
  },
  lineSpacing: (formatting) => {
    formatting.lineSpacing = 240;
  },
  lineSpacingRule: (formatting) => {
    formatting.lineSpacingRule = "auto";
  },
  snapToGrid: (formatting) => {
    formatting.snapToGrid = true;
  },
  beforeAutospacing: (formatting) => {
    formatting.beforeAutospacing = false;
  },
  afterAutospacing: (formatting) => {
    formatting.afterAutospacing = false;
  },
  spacingExplicit: null,
  spacingPreservedAttributes: null,
  indentLeft: (formatting) => {
    formatting.indentLeft = 0;
  },
  indentRight: (formatting) => {
    formatting.indentRight = 0;
  },
  // `w:firstLine` and `w:hanging` are one indent: stating either states both.
  indentFirstLine: (formatting) => {
    formatting.indentFirstLine = 0;
    formatting.hangingIndent = false;
  },
  hangingIndent: (formatting) => {
    formatting.hangingIndent = false;
  },
  indentPreservedAttributes: null,
  borders: null,
  shading: null,
  tabs: null,
  keepNext: (formatting) => {
    formatting.keepNext = false;
  },
  keepLines: (formatting) => {
    formatting.keepLines = false;
  },
  widowControl: null,
  pageBreakBefore: (formatting) => {
    formatting.pageBreakBefore = false;
  },
  contextualSpacing: (formatting) => {
    formatting.contextualSpacing = false;
  },
  numPr: null,
  numPrFromStyle: null,
  numberingChangeXml: null,
  numberingInsertionXml: null,
  outlineLevel: null,
  styleId: null,
  frame: null,
  suppressLineNumbers: (formatting) => {
    formatting.suppressLineNumbers = false;
  },
  suppressAutoHyphens: (formatting) => {
    formatting.suppressAutoHyphens = false;
  },
  runProperties: null,
  runInWithNext: null,
  preserved: null,
} as const satisfies Resets<ParagraphFormatting>;

/** See {@link PARAGRAPH_RESETS}. */
const RUN_RESETS = {
  bold: null,
  boldCs: null,
  italic: null,
  italicCs: null,
  underline: (formatting) => {
    formatting.underline = { style: "none" };
  },
  strike: null,
  doubleStrike: null,
  vertAlign: (formatting) => {
    formatting.vertAlign = "baseline";
  },
  smallCaps: null,
  allCaps: null,
  hidden: null,
  noProof: (formatting) => {
    formatting.noProof = false;
  },
  color: null,
  highlight: (formatting) => {
    formatting.highlight = "none";
  },
  shading: null,
  fontSize: null,
  fontSizeCs: null,
  fontFamily: null,
  language: null,
  spacing: (formatting) => {
    formatting.spacing = 0;
  },
  position: (formatting) => {
    formatting.position = 0;
  },
  scale: (formatting) => {
    formatting.scale = 100;
  },
  kerning: (formatting) => {
    formatting.kerning = 0;
  },
  effect: null,
  emphasisMark: null,
  emboss: null,
  imprint: null,
  outline: null,
  shadow: null,
  rtl: (formatting) => {
    formatting.rtl = false;
  },
  cs: (formatting) => {
    formatting.cs = false;
  },
  styleId: null,
  preserved: null,
} as const satisfies Resets<TextFormatting>;

type StateResetsOptions<Formatting> = {
  formatting: Formatting;
  resets: Resets<Formatting>;
  /** Whether the destination's defaults state `key` and the source's do not. */
  lacks: (key: RecordField<Formatting>) => boolean;
};

/**
 * State the reset of every property the source lacks. One without a reset
 * stays unstated, so the isolated style still differs and the caller refuses.
 */
const stateResets = <Formatting>({
  formatting,
  resets,
  lacks,
}: StateResetsOptions<Formatting>): void => {
  const isField = (
    key: string,
  ): key is Extract<RecordField<Formatting>, string> => key in resets;
  for (const key of Object.keys(resets).filter(isField)) {
    const reset = resets[key];
    if (reset !== null && lacks(key)) reset(formatting);
  }
};

type FormattingLayers = {
  paragraph: DeepReadonly<ParagraphFormatting> | undefined;
  run: DeepReadonly<TextFormatting> | undefined;
};

type ResetBaseOptions = {
  style: Pick<Style, "type">;
  destinationStyles: StyleDefinitions;
};

/**
 * What a materialized style without `basedOn` resolves over in the
 * destination: its document defaults, for a paragraph style. A character or
 * table style sits above other styles, where a reset would override them, so
 * it states none.
 */
const resetBaseOf = ({
  style,
  destinationStyles,
}: ResetBaseOptions): FormattingLayers =>
  style.type === "paragraph"
    ? {
        paragraph: destinationStyles.docDefaults?.pPr,
        run: destinationStyles.docDefaults?.rPr,
      }
    : { paragraph: undefined, run: undefined };

type WithResetsOptions = {
  /** The formatting the materialized style must resolve to. */
  source: FormattingLayers;
  /** What the destination resolves beneath the style. */
  destination: FormattingLayers;
};

/** A materialized style's own formatting: the source's, plus the resets it needs. */
const formattingWithResets = ({
  source,
  destination,
}: WithResetsOptions): Pick<Style, "pPr" | "rPr"> => {
  const paragraphFormatting = writableCopy<ParagraphFormatting>(
    source.paragraph ?? {},
  );
  stateResets({
    formatting: paragraphFormatting,
    resets: PARAGRAPH_RESETS,
    lacks: (key) =>
      source.paragraph?.[key] === undefined &&
      destination.paragraph?.[key] !== undefined,
  });
  const textFormatting = writableCopy<TextFormatting>(source.run ?? {});
  stateResets({
    formatting: textFormatting,
    resets: RUN_RESETS,
    lacks: (key) =>
      source.run?.[key] === undefined && destination.run?.[key] !== undefined,
  });
  return {
    ...((source.paragraph !== undefined ||
      Object.keys(paragraphFormatting).length > 0) && {
      pPr: paragraphFormatting,
    }),
    ...((source.run !== undefined ||
      Object.keys(textFormatting).length > 0) && { rPr: textFormatting }),
  };
};

const materializeEffectiveDefaultParagraphStyle = ({
  styles,
  destinationStyles,
  theme,
  styleId,
  materializeThemeReferences,
}: {
  styles: StyleDefinitions;
  destinationStyles: StyleDefinitions;
  theme: DeepReadonly<Theme> | undefined;
  styleId: string;
  materializeThemeReferences: boolean;
}): MaterializedStyleResult => {
  const resolved = createStyleResolver(styles).resolveParagraphStyle(undefined);
  const destinationResolved =
    createStyleResolver(destinationStyles).resolveParagraphStyle(undefined);
  if (
    materializeThemeReferences &&
    hasThemeReference(resolved.paragraphFormatting)
  ) {
    return { status: "unalignable" };
  }
  const runFormatting = materializeThemeTextFormatting(
    resolved.runFormatting,
    theme,
    materializeThemeReferences,
  );
  if (runFormatting.status === "unalignable") return runFormatting;
  return {
    status: "ok",
    style: {
      styleId,
      type: "paragraph",
      ...formattingWithResets({
        source: {
          paragraph: resolved.paragraphFormatting,
          run: runFormatting.formatting,
        },
        destination: {
          paragraph: destinationResolved.paragraphFormatting,
          run: destinationResolved.runFormatting,
        },
      }),
    },
  };
};

const effectiveDefaultParagraphFormattingMatches = ({
  sourceStyles,
  destinationStyles,
  sourceTheme,
  destinationTheme,
  materializeThemeReferences,
}: {
  sourceStyles: StyleDefinitions;
  destinationStyles: StyleDefinitions;
  sourceTheme: DeepReadonly<Theme> | undefined;
  destinationTheme: DeepReadonly<Theme> | undefined;
  materializeThemeReferences: boolean;
}): boolean => {
  const sourceResolved =
    createStyleResolver(sourceStyles).resolveParagraphStyle(undefined);
  const destinationResolved =
    createStyleResolver(destinationStyles).resolveParagraphStyle(undefined);
  const sourceRunFormatting = materializeThemeTextFormatting(
    sourceResolved.runFormatting,
    sourceTheme,
    materializeThemeReferences,
  );
  const destinationRunFormatting = materializeThemeTextFormatting(
    destinationResolved.runFormatting,
    destinationTheme,
    materializeThemeReferences,
  );
  if (
    sourceRunFormatting.status === "unalignable" ||
    destinationRunFormatting.status === "unalignable" ||
    (materializeThemeReferences &&
      hasThemeReference(sourceResolved.paragraphFormatting)) ||
    (materializeThemeReferences &&
      hasThemeReference(destinationResolved.paragraphFormatting))
  ) {
    return false;
  }
  return (
    canonicalJson({
      pPr: sourceResolved.paragraphFormatting,
      rPr: sourceRunFormatting.formatting,
    }) ===
    canonicalJson({
      pPr: destinationResolved.paragraphFormatting,
      rPr: destinationRunFormatting.formatting,
    })
  );
};

const nextAvailableStyleAlias = ({
  taken,
  sequence,
}: {
  taken: ReadonlySet<string>;
  sequence: number;
}): string => {
  let candidate = `FolioImportedStyle${sequence}`;
  let suffix = sequence;
  while (taken.has(candidate)) {
    suffix += 1;
    candidate = `FolioImportedStyle${suffix}`;
  }
  return candidate;
};

const remapImportedStyle = ({
  style,
  styleIdMap,
  isolatedDefaultStyleIds,
}: {
  style: Style;
  styleIdMap: ReadonlyMap<string, string>;
  isolatedDefaultStyleIds: ReadonlySet<string>;
}): Style => {
  const { default: _default, ...withoutDefault } = style;
  return {
    ...(isolatedDefaultStyleIds.has(style.styleId) ? withoutDefault : style),
    styleId: styleIdMap.get(style.styleId) ?? style.styleId,
    ...(style.basedOn !== undefined && {
      basedOn: styleIdMap.get(style.basedOn) ?? style.basedOn,
    }),
    ...(style.link !== undefined && {
      link: styleIdMap.get(style.link) ?? style.link,
    }),
    ...(style.next !== undefined && {
      next: styleIdMap.get(style.next) ?? style.next,
    }),
  };
};

/**
 * Add the target style definitions required by a comparison without changing
 * existing package resources. A referenced style is only portable when both
 * packages have the same document defaults and theme: those resources take
 * part in OOXML style resolution even when a style definition itself is new.
 */
export const importReferencedStyleDefinitions = ({
  sourceStyles: originalSourceStyles,
  destinationStyles,
  sourceTheme,
  destinationTheme,
  referencedStyleIds,
  reservedStyleIds = [],
  materializeDefaultParagraphStyle = false,
  numberingReferenceMap,
}: ImportReferencedStyleDefinitionsOptions): ImportReferencedStyleDefinitionsResult => {
  const sourceStyles =
    originalSourceStyles &&
    numberingReferenceMap &&
    numberingReferenceMap.size > 0
      ? {
          ...originalSourceStyles,
          styles: originalSourceStyles.styles.map((style) => {
            const numbering = style.pPr?.numPr;
            const numId =
              numbering?.kind === "reference"
                ? numberingReferenceMap.get(numbering.numId)
                : undefined;
            if (numId === undefined || numbering?.kind !== "reference")
              return style;
            return {
              ...style,
              pPr: {
                ...style.pPr,
                numPr: paragraphNumberingReference({
                  numId,
                  ...(numbering.ilvl !== undefined && { ilvl: numbering.ilvl }),
                }),
              },
            };
          }),
        }
      : originalSourceStyles;
  const requested = [...new Set(referencedStyleIds)].toSorted();
  if (requested.length === 0 && !materializeDefaultParagraphStyle) {
    return {
      status: "unchanged",
      styles: destinationStyles,
      styleIdMap: new Map(),
      importedStyleIds: [],
    };
  }
  // A package with no `styles.xml` is one whose styles are OOXML's built-in
  // defaults, not one that cannot be compared. When neither side defines any
  // and nothing names a definition, the two formatting contexts are the same
  // context and there is nothing to isolate. Only a request for a named
  // definition needs a part to read it from.
  if (requested.length === 0 && !sourceStyles && !destinationStyles) {
    return {
      status: "unchanged",
      styles: destinationStyles,
      styleIdMap: new Map(),
      importedStyleIds: [],
    };
  }
  if (!sourceStyles) {
    return {
      status: "unalignable",
      detail: "the target has no style definitions",
    };
  }
  if (!destinationStyles) {
    return {
      status: "unalignable",
      detail: "the base has no style definitions",
    };
  }

  const sourceById = new Map(
    sourceStyles.styles.map((style) => [style.styleId, style]),
  );
  const destinationById = new Map(
    destinationStyles.styles.map((style) => [style.styleId, style]),
  );
  const reserved = new Set(reservedStyleIds);
  const required = new Set<string>();
  const pending = [...requested];
  while (pending.length > 0) {
    const styleId = pending.pop();
    if (!styleId || required.has(styleId)) {
      continue;
    }
    const source = sourceById.get(styleId);
    if (!source) {
      return {
        status: "unalignable",
        detail: `referenced target style ${styleId} is missing`,
      };
    }
    required.add(styleId);
    pending.push(...styleDependencies(source));
  }

  const imported = [...required].toSorted();
  const taken = new Set([
    ...sourceById.keys(),
    ...destinationById.keys(),
    ...reserved,
  ]);
  const styleIdMap = new Map<string, string>();
  const isolatedDefaultStyleIds = new Set<string>();
  let aliasSequence = 1;
  for (const styleId of imported) {
    const source = sourceById.get(styleId);
    const destination = destinationById.get(styleId);
    if (!source) {
      return {
        status: "unalignable",
        detail: `referenced target style ${styleId} is missing`,
      };
    }
    const conflictsWithBase =
      destination !== undefined &&
      canonicalJson(source) !== canonicalJson(destination);
    if (
      conflictsWithBase ||
      (!destination && (reserved.has(styleId) || source.default))
    ) {
      const alias = nextAvailableStyleAlias({ taken, sequence: aliasSequence });
      aliasSequence += 1;
      taken.add(alias);
      styleIdMap.set(styleId, alias);
      if (source.default) isolatedDefaultStyleIds.add(styleId);
      continue;
    }
    styleIdMap.set(styleId, styleId);
  }

  const contextMatches =
    canonicalJson(sourceStyles.docDefaults) ===
      canonicalJson(destinationStyles.docDefaults) &&
    themesMatch(sourceTheme, destinationTheme);
  const materializeThemeReferences = !themesMatch(
    sourceTheme,
    destinationTheme,
  );
  const additions = sourceStyles.styles.filter(
    ({ styleId }) =>
      required.has(styleId) &&
      (!destinationById.has(styleId) || styleIdMap.get(styleId) !== styleId),
  );
  const needsDefaultParagraphStyle =
    materializeDefaultParagraphStyle &&
    !effectiveDefaultParagraphFormattingMatches({
      sourceStyles,
      destinationStyles,
      sourceTheme,
      destinationTheme,
      materializeThemeReferences,
    });
  if (contextMatches && !needsDefaultParagraphStyle) {
    if (additions.length === 0) {
      return {
        status: "unchanged",
        styles: destinationStyles,
        styleIdMap,
        importedStyleIds: [],
      };
    }
    return {
      status: "imported",
      styles: {
        ...destinationStyles,
        styles: [
          ...destinationStyles.styles,
          ...additions.map((style) =>
            remapImportedStyle({ style, styleIdMap, isolatedDefaultStyleIds }),
          ),
        ],
      },
      styleIdMap,
      importedStyleIds: additions.map(({ styleId }) => styleId),
    };
  }
  const materializedStyles: Style[] = [];
  for (const style of additions) {
    if (contextMatches) {
      materializedStyles.push(
        remapImportedStyle({ style, styleIdMap, isolatedDefaultStyleIds }),
      );
      continue;
    }
    const result = materializeEffectiveStyle({
      style,
      styles: sourceStyles,
      destinationStyles,
      theme: sourceTheme,
      materializeThemeReferences,
    });
    if (result.status === "unalignable") {
      return {
        status: "unalignable",
        detail: `referenced style ${style.styleId} has formatting that cannot be materialized`,
      };
    }
    materializedStyles.push(
      remapImportedStyle({
        style: result.style,
        styleIdMap,
        isolatedDefaultStyleIds,
      }),
    );
  }
  let defaultParagraphStyleId: string | undefined;
  let materializedDefaultParagraphStyle: Style | undefined;
  if (needsDefaultParagraphStyle) {
    defaultParagraphStyleId = nextAvailableStyleAlias({
      taken,
      sequence: aliasSequence,
    });
    const result = materializeEffectiveDefaultParagraphStyle({
      styles: sourceStyles,
      destinationStyles,
      theme: sourceTheme,
      styleId: defaultParagraphStyleId,
      materializeThemeReferences,
    });
    if (result.status === "unalignable") {
      return {
        status: "unalignable",
        detail:
          "default paragraph formatting cannot be isolated from the base formatting context",
      };
    }
    materializedDefaultParagraphStyle = result.style;
    materializedStyles.push(result.style);
  }
  if (materializedStyles.length === 0) {
    return {
      status: "unchanged",
      styles: destinationStyles,
      styleIdMap,
      importedStyleIds: [],
    };
  }
  const candidateStyles = {
    ...destinationStyles,
    styles: [...destinationStyles.styles, ...materializedStyles],
  };
  const sourceResolver = createStyleResolver(sourceStyles);
  const candidateResolver = createStyleResolver(candidateStyles);
  for (const style of additions) {
    const candidateStyleId = styleIdMap.get(style.styleId) ?? style.styleId;
    const sourceResolved = styleLayersOf({
      resolver: sourceResolver,
      styleId: style.styleId,
      type: style.type,
    });
    const candidateResolved = styleLayersOf({
      resolver: candidateResolver,
      styleId: candidateStyleId,
      type: style.type,
    });
    const sourceRunFormatting = materializeThemeTextFormatting(
      sourceResolved.runFormatting,
      sourceTheme,
      materializeThemeReferences,
    );
    const candidateRunFormatting = materializeThemeTextFormatting(
      candidateResolved.runFormatting,
      destinationTheme,
      materializeThemeReferences,
    );
    if (
      sourceRunFormatting.status === "unalignable" ||
      candidateRunFormatting.status === "unalignable" ||
      (materializeThemeReferences &&
        hasThemeReference(sourceResolved.paragraphFormatting)) ||
      (materializeThemeReferences &&
        hasThemeReference(candidateResolved.paragraphFormatting))
    ) {
      return {
        status: "unalignable",
        detail: `referenced style ${style.styleId} differs after materializing its formatting`,
      };
    }
    // A materialized style states the resets its source resolution implies.
    const source = {
      paragraph: sourceResolved.paragraphFormatting,
      run: sourceRunFormatting.formatting,
    };
    const expected = contextMatches
      ? { pPr: source.paragraph, rPr: source.run }
      : formattingWithResets({
          source,
          destination: resetBaseOf({ style, destinationStyles }),
        });
    if (
      canonicalJson(expected) !==
      canonicalJson({
        pPr: candidateResolved.paragraphFormatting,
        rPr: candidateRunFormatting.formatting,
      })
    ) {
      return {
        status: "unalignable",
        detail: `referenced style ${style.styleId} differs after materializing its formatting`,
      };
    }
  }
  if (defaultParagraphStyleId !== undefined) {
    const sourceResolved = {
      paragraphFormatting: materializedDefaultParagraphStyle?.pPr,
      runFormatting: materializedDefaultParagraphStyle?.rPr,
    };
    const candidateResolved = candidateResolver.resolveParagraphStyle(
      defaultParagraphStyleId,
    );
    const sourceRunFormatting = {
      status: "ok" as const,
      formatting: sourceResolved.runFormatting,
    };
    const candidateRunFormatting = materializeThemeTextFormatting(
      candidateResolved.runFormatting,
      destinationTheme,
      materializeThemeReferences,
    );
    if (
      candidateRunFormatting.status === "unalignable" ||
      (materializeThemeReferences &&
        hasThemeReference(candidateResolved.paragraphFormatting)) ||
      canonicalJson({
        pPr: sourceResolved.paragraphFormatting,
        rPr: sourceRunFormatting.formatting,
      }) !==
        canonicalJson({
          pPr: candidateResolved.paragraphFormatting,
          rPr: candidateRunFormatting.formatting,
        })
    ) {
      return {
        status: "unalignable",
        detail:
          "default paragraph formatting cannot be isolated from the base formatting context",
      };
    }
  }
  return {
    status: "imported",
    styles: candidateStyles,
    styleIdMap,
    importedStyleIds: materializedStyles.map(({ styleId }) => styleId),
    ...(defaultParagraphStyleId !== undefined && { defaultParagraphStyleId }),
  };
};
