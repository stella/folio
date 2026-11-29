import { paragraphNumberingReference } from "@stll/docx-core/model";

import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import type {
  ColorValue,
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

const materializeEffectiveStyle = ({
  style,
  styles,
  theme,
  materializeThemeReferences,
}: {
  style: Style;
  styles: StyleDefinitions;
  theme: DeepReadonly<Theme> | undefined;
  materializeThemeReferences: boolean;
}): MaterializedStyleResult => {
  if (style.type === "numbering") return { status: "unalignable" };
  const resolver = createStyleResolver(styles);
  const resolved =
    style.type === "character"
      ? {
          paragraphFormatting: undefined,
          runFormatting: resolver.resolveRunStyle(style.styleId),
        }
      : resolver.resolveParagraphStyle(style.styleId);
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
  return {
    status: "ok",
    style: writableCopy<Style>({
      ...independent,
      ...((style.type === "paragraph" || style.type === "table") &&
        resolved.paragraphFormatting && {
          pPr: resolved.paragraphFormatting,
        }),
      ...(runFormatting.formatting && { rPr: runFormatting.formatting }),
      ...(style.tblStylePr && { tblStylePr: conditionalStyles }),
    }),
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
  const sourceParagraphFormatting = resolved.paragraphFormatting;
  const destinationParagraphFormatting =
    destinationResolved.paragraphFormatting;
  const materializedSpacing = {
    ...(sourceParagraphFormatting?.spaceBefore === undefined &&
      destinationParagraphFormatting?.spaceBefore !== undefined && {
        spaceBefore: 0,
      }),
    ...(sourceParagraphFormatting?.spaceAfter === undefined &&
      destinationParagraphFormatting?.spaceAfter !== undefined && {
        spaceAfter: 0,
      }),
    ...(sourceParagraphFormatting?.lineSpacing === undefined &&
      destinationParagraphFormatting?.lineSpacing !== undefined && {
        lineSpacing: 240,
      }),
    ...(sourceParagraphFormatting?.lineSpacingRule === undefined &&
      destinationParagraphFormatting?.lineSpacingRule !== undefined && {
        lineSpacingRule: "auto" as const,
      }),
    ...(sourceParagraphFormatting?.beforeAutospacing === undefined &&
      destinationParagraphFormatting?.beforeAutospacing !== undefined && {
        beforeAutospacing: false,
      }),
    ...(sourceParagraphFormatting?.afterAutospacing === undefined &&
      destinationParagraphFormatting?.afterAutospacing !== undefined && {
        afterAutospacing: false,
      }),
  };
  const paragraphFormatting =
    sourceParagraphFormatting || Object.keys(materializedSpacing).length > 0
      ? { ...sourceParagraphFormatting, ...materializedSpacing }
      : undefined;
  return {
    status: "ok",
    style: writableCopy<Style>({
      styleId,
      type: "paragraph",
      ...(paragraphFormatting && { pPr: paragraphFormatting }),
      ...(runFormatting.formatting && { rPr: runFormatting.formatting }),
    }),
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
    const sourceResolved =
      style.type === "character"
        ? {
            paragraphFormatting: undefined,
            runFormatting: sourceResolver.resolveRunStyle(style.styleId),
          }
        : sourceResolver.resolveParagraphStyle(style.styleId);
    const candidateResolved =
      style.type === "character"
        ? {
            paragraphFormatting: undefined,
            runFormatting: candidateResolver.resolveRunStyle(candidateStyleId),
          }
        : candidateResolver.resolveParagraphStyle(candidateStyleId);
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
