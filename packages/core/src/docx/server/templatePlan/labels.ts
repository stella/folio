/**
 * The automatic list label each paragraph of a story renders, counted with
 * the same marker code the document parser uses.
 */
import { finalizeParagraphFormatting } from "@stll/docx-core";
import type {
  LevelSuffix,
  ParagraphNumberingOverride,
} from "@stll/docx-core/model";

import type { ListRendering, Paragraph } from "../../../types/document";
import { bulletMarkerFontName, bulletTextFace } from "../../bulletMarkers";
import {
  computeListMarker,
  type ComputeListMarkerOptions,
} from "../../listMarkerComputation";
import { resolveListTemplateWithComponents } from "../../listTemplate";
import { computeListRendering, type NumberingMap } from "../../numberingParser";
import {
  mergeParagraphNumbering,
  paragraphNumberingReference,
  resolveParagraphNumbering,
} from "../../numberingReference";
import type { StyleMap } from "../../styleParser";
import { englishCardinal, englishOrdinal } from "./spelledNumbers";
import type { DocxBlockNumbering } from "./types";

export type ParagraphLabel = {
  label: string | null;
  numbering: DocxBlockNumbering | null;
  /**
   * The label as a `REF \n \t` field shows it: number parts and delimiters,
   * without the words of the level text and without a trailing period.
   */
  numberOnly: string | null;
  /** The label as a `REF \n` field shows it: without a trailing period. */
  paragraphNumber: string | null;
  /**
   * The label and what its list puts after it, when the label can stand as
   * text: it reads the same wherever the file is opened. A bullet stands as
   * the character its mark shows. Null for an ordinal or a number in words
   * in a language whose way of writing it is not known.
   */
  asText: { label: string; suffix: LevelSuffix } | null;
};

const NO_LABEL: ParagraphLabel = {
  label: null,
  numbering: null,
  numberOnly: null,
  paragraphNumber: null,
  asText: null,
};

/** Counter formats every consumer and language writes with the same
 *  characters; `none` writes no character at all (a level that only counts,
 *  cited as `%1` in front of the levels below it). */
const PLAIN_FORMATS: ReadonlySet<string> = new Set([
  "none",
  "decimal",
  "decimalZero",
  "upperRoman",
  "lowerRoman",
  "upperLetter",
  "lowerLetter",
]);

/**
 * Formats a language writes out in words, by language. A language not
 * listed here has no entry: its words are not known.
 */
const SPELLED: Readonly<
  Record<string, Readonly<Record<string, (value: number) => string | null>>>
> = {
  en: { cardinalText: englishCardinal, ordinalText: englishOrdinal },
};

/** Counter formats whose text depends on the paragraph's language. */
const BY_LANGUAGE: ReadonlySet<string> = new Set([
  "ordinal",
  "cardinalText",
  "ordinalText",
]);

const LEVEL_PLACEHOLDER = /%([1-9])/gu;

/**
 * What a block says of a bullet level: that it is one, and the text face its
 * mark is a character of. `mark` is the level's own text, before it is read
 * as the glyph it paints.
 */
const bulletFacts = (
  { isBullet, markerFormatting }: ListRendering,
  mark: string,
): Pick<DocxBlockNumbering, "bullet" | "bulletFont"> => {
  if (!isBullet) {
    return {};
  }
  const face = bulletTextFace(mark, bulletMarkerFontName(markerFormatting));
  return face === undefined
    ? { bullet: true }
    : { bullet: true, bulletFont: face };
};

/** A character of the private use area: a glyph of a symbol font. */
const PRIVATE_USE = /[\uE000-\uF8FF]/u;

/**
 * A bullet's mark as text: the mark as the reader shows it, a character of
 * Unicode (a symbol font's code is read as the character it paints, an
 * unknown one as a plain bullet). A mark left in a symbol font's private
 * range is written nowhere.
 */
const bulletAsText = (
  label: string,
  suffix: LevelSuffix | undefined,
): ParagraphLabel["asText"] =>
  label.trim() === "" || PRIVATE_USE.test(label)
    ? null
    : { label, suffix: suffix ?? "tab" };

type AsTextOptions = {
  label: string;
  /** The level text the label was rendered from. */
  template: string;
  levelFormats: readonly string[] | undefined;
  suffix: LevelSuffix | undefined;
  /** Whether the paragraph's language writes `ordinal` and the counters in
   *  words a known way. */
  writtenKnown: boolean;
};

const labelAsText = ({
  label,
  template,
  levelFormats,
  suffix,
  writtenKnown,
}: AsTextOptions): ParagraphLabel["asText"] => {
  if (label.trim() === "") {
    return null;
  }
  for (const [, digit] of template.matchAll(LEVEL_PLACEHOLDER)) {
    const format = levelFormats?.[Number(digit) - 1];
    const plain =
      format !== undefined &&
      (PLAIN_FORMATS.has(format) || (BY_LANGUAGE.has(format) && writtenKnown));
    if (!plain) {
      return null;
    }
  }
  return { label, suffix: suffix ?? "tab" };
};

/**
 * The numbering a style binds its paragraphs to. A style that names a list
 * without a level takes the level of that list which names the style back
 * (`w:pStyle`), as the consumer that wrote it does.
 */
export const styleNumbering = (
  styleId: string | null,
  styles: StyleMap,
  numbering: NumberingMap | null,
): ParagraphNumberingOverride | undefined => {
  if (styleId === null) {
    return undefined;
  }
  const stated = styles.get(styleId)?.pPr?.numPr;
  if (
    stated === undefined ||
    stated.kind !== "reference" ||
    stated.ilvl !== undefined ||
    numbering === null
  ) {
    return stated;
  }
  const abstractNumId = numbering.getAbstractNumId(stated.numId);
  const abstract =
    abstractNumId === null ? null : numbering.getAbstract(abstractNumId);
  const levelByStyle = new Map(
    (abstract?.levels ?? []).flatMap(({ pStyle, ilvl }) =>
      pStyle === undefined ? [] : [[pStyle, ilvl] as const],
    ),
  );
  let cursor: string | undefined = styleId;
  const seen = new Set<string>();
  while (cursor !== undefined && !seen.has(cursor)) {
    seen.add(cursor);
    const ilvl = levelByStyle.get(cursor);
    if (ilvl !== undefined) {
      return paragraphNumberingReference({ numId: stated.numId, ilvl });
    }
    cursor = styles.get(cursor)?.basedOn;
  }
  return stated;
};

const stripTrailingPeriods = (value: string): string =>
  value.replace(/\.+$/u, "");

/**
 * The `ordinal` format by the language of the paragraph mark, as the
 * reference consumer prints it: Czech, German, Hungarian and Polish write
 * the number with a period, French `1er` and `2e`, English `1st`. A language
 * not listed here has no entry: its ordinals are not known to be any of
 * these (Slovak, for one, prints the English `1st`).
 */
const withPeriod = (value: number): string => `${String(value)}.`;
const ORDINALS: Readonly<Record<string, (value: number) => string>> = {
  cs: withPeriod,
  de: withPeriod,
  fr: (value) => (value === 1 ? "1er" : `${String(value)}e`),
  hu: withPeriod,
  pl: withPeriod,
};

const primaryLanguage = (language: string | null): string | null =>
  language === null
    ? null
    : (language.split(/[-_]/u).at(0)?.toLowerCase() ?? null);

type RenderOptions = {
  template: string;
  counters: readonly number[];
  levelFormats: Parameters<
    typeof resolveListTemplateWithComponents
  >[0]["levelFormats"];
  forceDecimal: boolean;
  /** The paragraph mark's language. */
  language: string | null;
};

type RenderedLabel = ReturnType<typeof resolveListTemplateWithComponents> & {
  /** Whether a counter of the label is written by the language. */
  byLanguage: boolean;
  /** Whether the language's way of writing it is known. */
  known: boolean;
};

/**
 * A level text over its counters, ordinals and counters in words written
 * by the language.
 */
const renderLabel = ({
  template,
  counters,
  levelFormats,
  forceDecimal,
  language,
}: RenderOptions): RenderedLabel => {
  const rendered = resolveListTemplateWithComponents({
    template,
    counters,
    levelFormats,
    forceDecimal,
  });
  const formatOf = (level: number): string | undefined =>
    forceDecimal ? undefined : levelFormats?.[level];
  const byLanguage = rendered.components.some(({ level }) =>
    BY_LANGUAGE.has(formatOf(level) ?? ""),
  );
  if (!byLanguage) {
    return { ...rendered, byLanguage: false, known: true };
  }
  const primary = primaryLanguage(language);
  const ordinal = primary === null ? undefined : ORDINALS[primary];
  const spelled = primary === null ? undefined : SPELLED[primary];
  // How the language writes a counter of a level: undefined keeps the text
  // the shared marker code wrote (English ordinals and every format that
  // does not depend on the language), null is a way not known.
  const writerOf = (
    level: number,
  ): ((value: number) => string | null) | null | undefined => {
    const format = formatOf(level);
    if (format === "ordinal") {
      return ordinal ?? (primary === "en" ? undefined : null);
    }
    if (format === "cardinalText" || format === "ordinalText") {
      return spelled?.[format] ?? null;
    }
    return undefined;
  };
  let value = "";
  let cursor = 0;
  let known = true;
  const components = rendered.components.map((component) => {
    const { level, start, end } = component;
    value += rendered.value.slice(cursor, start);
    cursor = end;
    const writer = writerOf(level);
    const written =
      writer === undefined || writer === null
        ? null
        : writer(counters[level] ?? 0);
    if (writer === null || (writer !== undefined && written === null)) {
      known = false;
    }
    const moved = { ...component, start: value.length };
    value += written ?? rendered.value.slice(start, end);
    return { ...moved, end: value.length };
  });
  value += rendered.value.slice(cursor);
  return { value, components, byLanguage: true, known };
};

/**
 * Drop the literal runs of a level text that hold a letter. Of the others
 * a `\t` field keeps the delimiters and drops the blanks: `Part %1 -` gives
 * `B-`.
 */
const numberOnlyLabel = ({ value, components }: RenderedLabel): string => {
  let out = "";
  let cursor = 0;
  const literal = (text: string): string =>
    /\p{L}/u.test(text) ? "" : text.replaceAll(/\s+/gu, "");
  for (const { start, end } of components) {
    out += literal(value.slice(cursor, start)) + value.slice(start, end);
    cursor = end;
  }
  out += literal(value.slice(cursor));
  return stripTrailingPeriods(out.trim());
};

export type LabelCounter = {
  next: (paragraph: {
    styleId: string | null;
    numPr: ParagraphNumberingOverride | undefined;
    /** The language the paragraph mark states itself, or null. */
    language?: string | null;
    /** The paragraph ends a section and holds nothing else. */
    holdsOnlySectionMark: boolean;
  }) => ParagraphLabel;
};

type LabelCounterOptions = {
  numbering: NumberingMap | null;
  styles: StyleMap;
  /** The style a paragraph without `w:pStyle` takes. */
  defaultStyleId: string | null;
  /** The language the document defaults give every run. */
  defaultLanguage?: string | null;
};

/**
 * The language each style gives a paragraph mark: its own, or the one of
 * the nearest style it is based on. Resolved once per style, so a long
 * `basedOn` chain is walked once however many paragraphs use it.
 */
const createStyleLanguages = (
  styles: StyleMap,
): ((styleId: string | null) => string | null) => {
  const resolved = new Map<string, string | null>();
  return (styleId) => {
    if (styleId === null) {
      return null;
    }
    const walked = new Set<string>();
    let language: string | null = null;
    let cursor: string | undefined = styleId;
    while (cursor !== undefined && !walked.has(cursor)) {
      const known = resolved.get(cursor);
      if (known !== undefined) {
        language = known;
        break;
      }
      walked.add(cursor);
      const style = styles.get(cursor);
      const stated = style?.rPr?.language?.val;
      if (stated !== undefined) {
        language = stated;
        break;
      }
      cursor = style?.basedOn;
    }
    for (const id of walked) {
      resolved.set(id, language);
    }
    return language;
  };
};

/** A counter over one story; call `next` for every paragraph in document order. */
export const createLabelCounter = ({
  numbering,
  styles,
  defaultStyleId,
  defaultLanguage = null,
}: LabelCounterOptions): LabelCounter => {
  const counters: ComputeListMarkerOptions = {
    numbering,
    listCounters: new Map(),
    abstractCounters: new Map(),
    startedLevels: new Set(),
  };
  const styleLanguage = createStyleLanguages(styles);
  return {
    next: ({ styleId, numPr, language = null, holdsOnlySectionMark }) => {
      const fromStyle = styleNumbering(
        styleId ?? defaultStyleId,
        styles,
        numbering,
      );
      const inherits =
        fromStyle !== undefined &&
        (numPr === undefined || numPr.kind === "levelOnly");
      const effective = inherits
        ? mergeParagraphNumbering(fromStyle, numPr)
        : numPr;
      const resolved = resolveParagraphNumbering(effective);
      const listRendering =
        numbering !== null && resolved.kind === "reference"
          ? computeListRendering(
              { numId: resolved.numId, ilvl: resolved.ilvl },
              numbering,
            )
          : null;
      const formatting = finalizeParagraphFormatting({
        ...(numPr === undefined ? {} : { numPr }),
        ...(inherits ? { numPrFromStyle: fromStyle } : {}),
      });
      const paragraph: Paragraph = {
        type: "paragraph",
        content: [],
        ...(formatting === undefined ? {} : { formatting }),
        ...(listRendering === null ? {} : { listRendering }),
        // The mark's section record itself is not read: only that it ends one.
        ...(holdsOnlySectionMark ? { sectionProperties: {} } : {}),
      };
      const template = listRendering?.marker ?? "";
      const advance = computeListMarker(paragraph, counters);
      if (
        advance === null ||
        listRendering === null ||
        numbering === null ||
        resolved.kind !== "reference"
      ) {
        return NO_LABEL;
      }
      const abstractNumId = numbering.getAbstractNumId(resolved.numId);
      const rendered = renderLabel({
        template,
        counters: advance.counters,
        levelFormats: listRendering.levelNumFmts,
        forceDecimal: listRendering.isLegal === true,
        // The mark's own language, its style's, or the document default.
        language:
          language ??
          styleLanguage(styleId ?? defaultStyleId) ??
          defaultLanguage,
      });
      // The shared marker code writes every ordinal the English way.
      const label =
        rendered.byLanguage && rendered.known
          ? rendered.value
          : listRendering.marker;
      const numberingInfo: DocxBlockNumbering | null =
        abstractNumId === null
          ? null
          : {
              numId: resolved.numId,
              ilvl: resolved.ilvl,
              abstractNumId,
              ...bulletFacts(listRendering, template),
              ...(template === "" || listRendering.isBullet
                ? {}
                : { lvlText: template, numFmt: listRendering.numFmt }),
              ...(listRendering.isLegal === true
                ? { legal: true as const }
                : {}),
            };
      // A level whose run properties hide it counts and shows nothing.
      if (listRendering.markerHidden === true) {
        return { ...NO_LABEL, numbering: numberingInfo };
      }
      if (listRendering.isBullet) {
        return {
          label,
          numbering: numberingInfo,
          numberOnly: null,
          paragraphNumber: null,
          asText: bulletAsText(label, listRendering.markerSuffix),
        };
      }
      return {
        label,
        numbering: numberingInfo,
        asText: labelAsText({
          label,
          template,
          levelFormats: listRendering.levelNumFmts,
          suffix: listRendering.markerSuffix,
          writtenKnown: rendered.known,
        }),
        paragraphNumber: stripTrailingPeriods(label.trim()),
        numberOnly: numberOnlyLabel(rendered),
      };
    },
  };
};
