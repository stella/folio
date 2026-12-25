import type { CounterFormat } from "../types/document";
import { isLanguageCounter, languageCounter } from "./languageCounters";
import { formatOoxmlCounter } from "./ooxmlCounterFormatter";

export type ResolvedListComponent = {
  level: number;
  relativeStart: number;
  start: number;
  end: number;
};

export type ResolvedListTemplate = {
  value: string;
  components: readonly ResolvedListComponent[];
  /**
   * Whether a language writes one of the counters, and whether how it does is
   * known for all of them; an unknown one stands in digits.
   */
  written: "alike" | "byLanguage" | "unknown";
};

type ResolveListTemplateOptions = {
  template: string;
  counters: readonly number[];
  levelFormats?: readonly (CounterFormat | undefined)[] | undefined;
  forceDecimal?: boolean | undefined;
  /** The language of the paragraph mark, asked for a counter a language writes. */
  language: () => string | undefined;
};

export function resolveListTemplate(
  options: ResolveListTemplateOptions,
): string {
  return resolveListTemplateWithComponents(options).value;
}

export function resolveListTemplateWithComponents({
  template,
  counters,
  levelFormats,
  forceDecimal = false,
  language,
}: ResolveListTemplateOptions): ResolvedListTemplate {
  const components: ResolvedListComponent[] = [];
  let value = "";
  let sourceEnd = 0;
  let written: ResolvedListTemplate["written"] = "alike";
  for (const match of template.matchAll(/%(?<digit>\d)(?<punct>[.):\]])?/gu)) {
    const sourceStart = match.index;
    const relativeStart = value.length;
    value += template.slice(sourceEnd, sourceStart);
    sourceEnd = sourceStart + match[0].length;

    const index = Number.parseInt(match.groups?.["digit"] ?? "", 10) - 1;
    const counter = counters[index];
    if (index < 0 || counter === undefined || !Number.isFinite(counter)) {
      value += match.groups?.["punct"] ?? "";
      continue;
    }
    const format = forceDecimal ? "decimal" : levelFormats?.[index];
    let formatted: string | null = null;
    if (isLanguageCounter(format)) {
      formatted = languageCounter(counter, format, language());
      if (formatted === null) written = "unknown";
      else if (written === "alike") written = "byLanguage";
    }
    formatted ??= formatOoxmlCounter(counter, format);
    if (!formatted) {
      continue;
    }
    const start = value.length;
    value += formatted;
    components.push({ level: index, relativeStart, start, end: value.length });
    value += match.groups?.["punct"] ?? "";
  }
  value += template.slice(sourceEnd);
  return { value, components, written };
}
