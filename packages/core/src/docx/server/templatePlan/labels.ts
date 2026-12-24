/**
 * The automatic list label each paragraph of a story renders, counted with
 * the same marker code the document parser uses.
 */
import { finalizeParagraphFormatting } from "@stll/docx-core";
import type {
  LevelSuffix,
  ParagraphNumberingOverride,
} from "@stll/docx-core/model";

import type {
  CounterFormat,
  ListRendering,
  Paragraph,
} from "../../../types/document";
import { bulletMarkerFontName, bulletTextFace } from "../../bulletMarkers";
import { isLanguageCounter } from "../../languageCounters";
import {
  computeListMarker,
  type ComputeListMarkerOptions,
} from "../../listMarkerComputation";
import {
  type ResolvedListTemplate,
  resolveListTemplateWithComponents,
} from "../../listTemplate";
import { computeListRendering, type NumberingMap } from "../../numberingParser";
import {
  mergeParagraphNumbering,
  paragraphNumberingReference,
  resolveParagraphNumbering,
} from "../../numberingReference";
import type { StyleMap } from "../../styleParser";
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
  levelFormats: readonly CounterFormat[] | undefined;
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
      (PLAIN_FORMATS.has(format) ||
        (isLanguageCounter(format) && writtenKnown));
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
 * Drop the literal runs of a level text that hold a letter. Of the others
 * a `\t` field keeps the delimiters and drops the blanks: `Part %1 -` gives
 * `B-`.
 */
const numberOnlyLabel = ({
  value,
  components,
}: ResolvedListTemplate): string => {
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
    // The label is written below, where a way not known is told apart.
    styleLanguage: () => undefined,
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
      const rendered = resolveListTemplateWithComponents({
        template,
        counters: advance.counters,
        levelFormats: listRendering.levelNumFmts,
        forceDecimal: listRendering.isLegal === true,
        // The mark's own language, its style's, or the document default.
        language: () =>
          language ??
          styleLanguage(styleId ?? defaultStyleId) ??
          defaultLanguage ??
          undefined,
      });
      const label =
        rendered.written === "byLanguage"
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
          writtenKnown: rendered.written !== "unknown",
        }),
        paragraphNumber: stripTrailingPeriods(label.trim()),
        numberOnly: numberOnlyLabel(rendered),
      };
    },
  };
};
