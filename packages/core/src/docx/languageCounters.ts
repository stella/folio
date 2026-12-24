/**
 * Counter formats whose text depends on a language: `ordinal`, `cardinalText`
 * and `ordinalText` (§17.18.59). A list marker is written in the language of
 * its paragraph's mark.
 */
import type { CounterFormat, TextFormatting } from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { formatOoxmlCounter } from "./ooxmlCounterFormatter";
import { englishCardinal, englishOrdinal } from "./spelledNumbers";

type LanguageCounterFormat = "ordinal" | "cardinalText" | "ordinalText";
type CounterWriter = (value: number) => string | null;

const withPeriod: CounterWriter = (value) => `${String(value)}.`;

/**
 * The formats each language is known to write, as the reference consumer
 * prints them. A language or format not listed here has no known text: its
 * counters keep the digits of `formatOoxmlCounter`.
 */
const WRITERS: Readonly<
  Record<
    string,
    Readonly<Partial<Record<LanguageCounterFormat, CounterWriter>>>
  >
> = {
  cs: { ordinal: withPeriod },
  de: { ordinal: withPeriod },
  en: {
    ordinal: (value) => formatOoxmlCounter(value, "ordinal"),
    cardinalText: englishCardinal,
    ordinalText: englishOrdinal,
  },
  fr: {
    ordinal: (value) => (value === 1 ? "1er" : `${String(value)}e`),
  },
  hu: { ordinal: withPeriod },
  pl: { ordinal: withPeriod },
};

/** Whether the language writes the format; digits and letters are the same in all. */
export const isLanguageCounter = (
  format: CounterFormat | undefined,
): format is LanguageCounterFormat =>
  format === "ordinal" || format === "cardinalText" || format === "ordinalText";

const primaryLanguage = (language: string): string =>
  (language.split(/[-_]/u).at(0) ?? "").toLowerCase();

/** The counter as the language writes it, or null when that is not known. */
export const languageCounter = (
  value: number,
  format: LanguageCounterFormat,
  language: string | undefined,
): string | null =>
  language === undefined
    ? null
    : (WRITERS[primaryLanguage(language)]?.[format]?.(value) ?? null);

type ResolveMarkerLanguageOptions = {
  /** What each level the marker can name counts in. */
  levelFormats: readonly CounterFormat[] | undefined;
  /** The properties the paragraph states on its own mark. */
  mark: DeepReadonly<TextFormatting> | undefined;
  /** The language the mark inherits from its style and the document defaults. */
  inherited: () => string | undefined;
};

/** The mark's language, for a marker that has a counter some language writes. */
export const resolveMarkerLanguage = ({
  levelFormats,
  mark,
  inherited,
}: ResolveMarkerLanguageOptions): string | undefined =>
  levelFormats?.some(isLanguageCounter) === true
    ? (mark?.language?.val ?? inherited())
    : undefined;
