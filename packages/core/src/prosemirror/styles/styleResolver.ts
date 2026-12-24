/**
 * Style Resolver for ProseMirror Editor
 *
 * Resolves OOXML style definitions to final paragraph and run properties.
 * Handles the cascade:
 * 1. Document defaults (docDefaults)
 * 2. Normal style (if no explicit styleId)
 * 3. Style chain (basedOn inheritance - already resolved by styleParser)
 * 4. Inline properties
 *
 * For paragraphs inside a table cell, `resolveParagraphStyleInTable` inserts
 * an additional layer between docDefaults and the Normal/style chain: the
 * enclosing table style's modeled paragraph properties (`w:pPr`). See its doc
 * comment for the full cascade order.
 *
 * Based on ECMA-376 style cascade rules.
 */

import {
  type BuiltInStyleIndex,
  createBuiltInStyleIndex,
} from "../../docx/builtInStyles";
import {
  BUILT_IN_DEFAULT_PARAGRAPH_FORMATTING,
  resolveDefaultParagraphStyle,
} from "../../docx/defaultParagraphStyle";
import type { StyleLanguage } from "../../docx/languageCounters";
import { mergeParagraphNumbering } from "../../docx/numberingReference";
import type {
  DocDefaults,
  ParagraphFormatting,
  ParagraphNumberingOverride,
  Style,
  StyleDefinitions,
  TextFormatting,
} from "../../types/document";
import type { DeepReadonly } from "../../types/documentModel";
import { mergeParagraphFormatting } from "../../utils/paragraphFormattingMerge";
import { cascadeStyleTextFormatting } from "./styleToggleCascade";
import type { CellParagraphOverlay } from "./tableParagraphProperties";

/**
 * Resolved style properties ready for rendering
 */
export type ResolvedParagraphStyle = DeepReadonly<{
  /** Paragraph formatting (alignment, spacing, indentation, etc.) */
  paragraphFormatting?: ParagraphFormatting;
  /** Default run formatting from the style */
  runFormatting?: TextFormatting;
}>;

/**
 * A style the resolver hands out: the document's own definition, shared with
 * the document and every other caller, so nobody may write to it.
 */
export type ReadonlyStyle = DeepReadonly<Style>;

/** Run formatting the resolver hands out; see {@link ReadonlyStyle}. */
export type ReadonlyTextFormatting = DeepReadonly<TextFormatting>;

/**
 * Paragraph fields sourced from the table style enclosing a cell paragraph:
 * the table style's own `w:pPr`, then the applicable
 * `w:tblStylePr` conditional region's `w:pPr` layered on top (already merged
 * by the caller — see `resolveTableBaseStyle`/`resolveTableStyleConditional`
 * in toProseDoc.ts).
 *
 * The overlay carries effective properties only, never source markup.
 */
export type TableCellParagraphSpacingOverlay = CellParagraphOverlay;

/**
 * Word's default-template Normal style, used as a last-resort fallback for a
 * bare document that ships neither a `Normal` style nor `w:docDefaults`: 8pt
 * (160 twips) after spacing, 1.08x line spacing — the values Word writes into
 * a freshly created document's Normal.
 *
 * It is NOT applied when the document provides `w:docDefaults`. Those are the
 * authoritative paragraph defaults per ECMA-376 §17.7.5; an empty
 * `w:pPrDefault` means zero spacing / single line, so synthesizing this style
 * over it wrongly inflates style-less paragraphs (e.g. generated-document
 * table cells whose author relied on the compact default). See
 * eigenpal/docx-editor#909.
 */
const BUILTIN_NORMAL_STYLE: Style = {
  styleId: "Normal",
  type: "paragraph",
  name: "Normal",
  default: true,
  pPr: BUILT_IN_DEFAULT_PARAGRAPH_FORMATTING,
};

const sourceDefinitions = new WeakMap<
  StyleResolver,
  DeepReadonly<StyleDefinitions>
>();

export const styleResolverSource = (
  resolver: StyleResolver,
): DeepReadonly<StyleDefinitions> | undefined =>
  sourceDefinitions.get(resolver);

/**
 * StyleResolver provides efficient access to resolved style properties
 */
export class StyleResolver {
  private readonly stylesById: Map<string, ReadonlyStyle>;
  private builtInStyleIndex: BuiltInStyleIndex | undefined;
  private readonly docDefaults: DeepReadonly<DocDefaults> | undefined;
  private readonly defaultParagraphStyle: ReadonlyStyle | undefined;
  private readonly defaultCharacterStyle: ReadonlyStyle | undefined;
  private readonly defaultTableStyle: ReadonlyStyle | undefined;

  constructor(styleDefinitions: DeepReadonly<StyleDefinitions> | undefined) {
    if (styleDefinitions !== undefined)
      sourceDefinitions.set(this, styleDefinitions);
    this.stylesById = new Map();
    this.docDefaults = styleDefinitions?.docDefaults;

    // Build lookup map
    if (styleDefinitions?.styles) {
      for (const style of styleDefinitions.styles) {
        if (style.styleId) {
          this.stylesById.set(style.styleId, style);
        }
      }
    }

    // Find default paragraph style
    this.defaultParagraphStyle = this.findDefaultStyle("paragraph");
    this.defaultCharacterStyle = this.findDefaultStyle("character");
    this.defaultTableStyle = this.findDefaultStyle("table");
  }

  /**
   * Get a style by ID
   */
  getStyle(styleId: string): ReadonlyStyle | undefined {
    return this.stylesById.get(styleId);
  }

  /**
   * This document's styles indexed by the built-in they are, so a consumer can
   * ask whether a paragraph is a heading without matching an English style id.
   * Built on first use and kept: the resolver outlives a single query, and the
   * outline sidebar rebuilds its heading list on every transaction.
   */
  get builtInStyles(): BuiltInStyleIndex {
    this.builtInStyleIndex ??= createBuiltInStyleIndex(
      this.stylesById.values(),
      this.docDefaults,
    );
    return this.builtInStyleIndex;
  }

  /**
   * Get all available paragraph styles (for toolbar dropdown)
   */
  getParagraphStyles(): ReadonlyStyle[] {
    const styles: ReadonlyStyle[] = [];
    for (const style of this.stylesById.values()) {
      if (style.type === "paragraph" && !style.hidden && !style.semiHidden) {
        styles.push(style);
      }
    }
    // Sort by uiPriority, then by name
    return styles.toSorted((a, b) => {
      const priorityA = a.uiPriority ?? 99;
      const priorityB = b.uiPriority ?? 99;
      if (priorityA !== priorityB) {
        return priorityA - priorityB;
      }
      return (a.name ?? a.styleId).localeCompare(b.name ?? b.styleId);
    });
  }

  /**
   * Resolve paragraph style properties, including docDefaults cascade
   *
   * @param styleId - The style ID to resolve (e.g., 'Heading1', 'Normal')
   * @returns Resolved paragraph and run formatting
   */
  resolveParagraphStyle(
    styleId: string | undefined | null,
  ): ResolvedParagraphStyle {
    return this.resolveParagraphStyleCascade(styleId, undefined);
  }

  /**
   * Resolve paragraph style properties for a paragraph inside a table cell,
   * layering the modeled enclosing-table paragraph fields into the
   * cascade between docDefaults and the paragraph's own style chain.
   *
   * Per ECMA-376 §17.7.2, a cell paragraph's properties resolve in this
   * order (later wins):
   *   1. docDefaults (`w:pPrDefault`)
   *   2. the enclosing table style's `w:pPr` (`tableParagraphOverlay`, here)
   *   3. the paragraph's own style chain (`w:pStyle` + `basedOn` ancestors)
   *   4. direct formatting on the paragraph (`w:pPr`)
   *
   * Layer 4 is applied by the caller (`paragraphFormattingToAttrs`), which
   * already prefers the paragraph's direct formatting over this method's
   * result. Layer 3 is applied below, after the overlay, so an explicit
   * paragraph style still wins over the table for any field it sets.
   *
   * @param styleId - The paragraph's style ID (e.g., 'Heading1', 'Normal')
   * @param tableParagraphOverlay - Modeled paragraph fields from the
   *   enclosing table style (base `pPr` merged with the applicable
   *   conditional region), or `undefined` when the paragraph isn't in a
   *   table cell, the table has no style, or the style sets none of them.
   * @returns Resolved paragraph and run formatting
   */
  resolveParagraphStyleInTable(
    styleId: string | undefined | null,
    tableParagraphOverlay: TableCellParagraphSpacingOverlay | undefined,
  ): ResolvedParagraphStyle {
    return this.resolveParagraphStyleCascade(styleId, tableParagraphOverlay);
  }

  private resolveParagraphFormatting(
    styleId: string | undefined | null,
    tableParagraphOverlay: TableCellParagraphSpacingOverlay | undefined,
  ): DeepReadonly<ParagraphFormatting> | undefined {
    const [defaults, overlay, style] = paragraphFormattingLayers({
      resolver: this,
      styleId,
      tableParagraphOverlay,
    });
    let formatting = defaults;
    if (overlay) {
      const { alignmentPrecedence, ...properties } = overlay;
      formatting = mergeParagraphFormatting(formatting, properties);
      // MS-DOCX §2.3.1. The default paragraph style’s left or start alignment
      // yields to the table. Direct formatting is applied after this merge.
      if (
        alignmentPrecedence === "tableOverDefaultLeft" &&
        (style?.alignment === "left" || style?.alignment === "start") &&
        style === this.defaultParagraphStyle?.pPr
      ) {
        return {
          ...mergeParagraphFormatting(formatting, style),
          alignment: overlay.alignment,
        };
      }
    }
    return mergeParagraphFormatting(formatting, style) ?? formatting;
  }

  private resolveParagraphStyleCascade(
    styleId: string | undefined | null,
    tableParagraphOverlay: TableCellParagraphSpacingOverlay | undefined,
  ): ResolvedParagraphStyle {
    const paragraphFormatting = this.resolveParagraphFormatting(
      styleId,
      tableParagraphOverlay,
    );
    const style = paragraphStyleFor(this, styleId);
    const runFormatting = cascadeStyleTextFormatting([
      { formatting: this.docDefaults?.rPr, type: "defaults" },
      { formatting: style?.rPr, type: "style" },
    ]).formatting;
    return {
      ...(paragraphFormatting ? { paragraphFormatting } : {}),
      ...(runFormatting ? { runFormatting } : {}),
    };
  }

  /**
   * Resolve the style applied to the paragraph that follows one styled with
   * `styleId` when the user presses Enter (OOXML `w:next`, §17.7.4.10).
   *
   * Returns null when the style has no `w:next`, when `next` points back at
   * the same style (the common heading-stays-heading case is handled by the
   * caller), when the style is unknown, when `next` is a dangling reference
   * to a style that does not exist, or when the target is not a paragraph
   * style (malformed DOCX may point `w:next` at a character or table style;
   * writing such an ID into a paragraph's `styleId` would create an invalid
   * reference).
   */
  getNextStyleId(styleId: string | undefined | null): string | null {
    if (!styleId) {
      return null;
    }
    const next = this.stylesById.get(styleId)?.next;
    if (!next || next === styleId) {
      return null;
    }
    const target = this.stylesById.get(next);
    if (!target || target.type !== "paragraph") {
      return null;
    }
    return next;
  }

  /**
   * Get all available table styles (for style gallery)
   */
  getTableStyles(): ReadonlyStyle[] {
    const styles: ReadonlyStyle[] = [];
    for (const style of this.stylesById.values()) {
      if (style.type === "table" && !style.hidden && !style.semiHidden) {
        styles.push(style);
      }
    }
    return styles.toSorted((a, b) => {
      const priorityA = a.uiPriority ?? 99;
      const priorityB = b.uiPriority ?? 99;
      if (priorityA !== priorityB) {
        return priorityA - priorityB;
      }
      return (a.name ?? a.styleId).localeCompare(b.name ?? b.styleId);
    });
  }

  /**
   * Resolve run (character) style properties
   *
   * @param styleId - The character style ID to resolve
   * @returns Resolved text formatting
   */
  resolveRunStyle(
    styleId: string | undefined | null,
  ): ReadonlyTextFormatting | undefined {
    const style = styleId
      ? this.stylesById.get(styleId)
      : this.defaultCharacterStyle;
    const result = cascadeStyleTextFormatting([
      { formatting: this.docDefaults?.rPr, type: "defaults" },
      { formatting: style?.rPr, type: "style" },
    ]).formatting;

    return result && Object.keys(result).length > 0 ? result : undefined;
  }

  /**
   * Get a character style's own properties WITHOUT docDefaults.
   * Used when the caller already has docDefaults applied (e.g., from paragraph style resolution).
   * This prevents docDefault fonts from incorrectly overriding paragraph style fonts.
   */
  getRunStyleOwnProperties(
    styleId: string | undefined | null,
  ): ReadonlyTextFormatting | undefined {
    if (!styleId) {
      return undefined;
    }

    const style = this.stylesById.get(styleId);
    if (!style?.rPr) {
      return undefined;
    }

    return Object.keys(style.rPr).length > 0 ? style.rPr : undefined;
  }

  /**
   * Get document defaults
   */
  getDocDefaults(): DeepReadonly<DocDefaults> | undefined {
    return this.docDefaults;
  }

  /**
   * Get default paragraph style (usually "Normal")
   */
  getDefaultParagraphStyle(): ReadonlyStyle | undefined {
    return this.defaultParagraphStyle;
  }

  /**
   * Get default character style.
   */
  getDefaultCharacterStyle(): ReadonlyStyle | undefined {
    return this.defaultCharacterStyle;
  }

  /**
   * Get default table style.
   */
  getDefaultTableStyle(): ReadonlyStyle | undefined {
    return this.defaultTableStyle;
  }

  /**
   * Check if a style exists
   */
  hasStyle(styleId: string): boolean {
    return this.stylesById.has(styleId);
  }

  // ============================================================================
  // Private helpers
  // ============================================================================

  private findDefaultStyle(
    type: "paragraph" | "character" | "table",
  ): ReadonlyStyle | undefined {
    // Only synthesize the default-template Normal for a bare document with no
    // docDefaults; when docDefaults exist they are the authoritative paragraph
    // defaults and an absent Normal must not re-introduce the template's
    // 8pt/1.08 spacing.
    if (type === "paragraph") {
      return (
        resolveDefaultParagraphStyle(this.stylesById.values()) ??
        (this.docDefaults ? undefined : BUILTIN_NORMAL_STYLE)
      );
    }
    for (const style of this.stylesById.values()) {
      if (style.type === type && style.default) {
        return style;
      }
    }
    return undefined;
  }
}

/**
 * Create a style resolver from document's style definitions
 */
export function createStyleResolver(
  styleDefinitions: DeepReadonly<StyleDefinitions> | undefined,
): StyleResolver {
  return new StyleResolver(styleDefinitions);
}

const paragraphStyleFor = (
  resolver: StyleResolver,
  styleId: string | undefined | null,
) =>
  (styleId ? resolver.getStyle(styleId) : undefined) ??
  resolver.getDefaultParagraphStyle();

type ParagraphFormattingLayersOptions = {
  resolver: StyleResolver;
  styleId: string | undefined | null;
  tableParagraphOverlay: TableCellParagraphSpacingOverlay | undefined;
};

/** Paragraph tiers available to consumers without a table context. */
const paragraphNumberingLayers = (
  resolver: StyleResolver,
  styleId: string | undefined | null,
) =>
  [
    resolver.getDocDefaults()?.pPr,
    paragraphStyleFor(resolver, styleId)?.pPr,
  ] as const;

const paragraphFormattingLayers = ({
  resolver,
  styleId,
  tableParagraphOverlay,
}: ParagraphFormattingLayersOptions) => {
  const [defaults, style] = paragraphNumberingLayers(resolver, styleId);
  return [defaults, tableParagraphOverlay, style] as const;
};

/**
 * The language a paragraph style and the document defaults give a paragraph
 * mark, resolved once per style.
 */
export const styleLanguageOf = (
  resolver: Pick<StyleResolver, "resolveParagraphStyle">,
): StyleLanguage => {
  const languages = new Map<string | undefined, string | undefined>();
  return (styleId) => {
    if (!languages.has(styleId))
      languages.set(
        styleId,
        resolver.resolveParagraphStyle(styleId).runFormatting?.language?.val,
      );
    return languages.get(styleId);
  };
};

/** The same ordered paragraph tiers, without unrelated run or paragraph fields. */
export const resolveStyleParagraphNumbering = (
  resolver: StyleResolver,
  styleId: string | undefined | null,
): ParagraphNumberingOverride | undefined => {
  let numbering: ParagraphFormatting["numPr"];
  for (const layer of paragraphNumberingLayers(resolver, styleId)) {
    numbering = mergeParagraphNumbering(numbering, layer?.numPr);
  }
  return numbering;
};
