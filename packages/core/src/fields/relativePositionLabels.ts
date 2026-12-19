/**
 * Localized relative position labels for `REF \p` and `PAGEREF \p` fields
 * (ECMA-376 Part 1 §17.16.5.45 and §17.16.5.51).
 *
 * Labels are selected by the field's OOXML language (`w:lang`), never the host
 * application's UI locale.
 */

export type RelativePositionLabels = {
  readonly above: string;
  readonly below: string;
  /** Template containing `{page}` placeholder(s) for cross-page PAGEREF `\p`. */
  readonly onPage: string;
};

const RELATIVE_POSITION_LABELS = {
  ar: { above: "أعلى", below: "أدناه", onPage: "في صفحة {page}" },
  cs: { above: "výše", below: "níže", onPage: "na straně {page}" },
  da: { above: "ovenfor", below: "nedenfor", onPage: "på side {page}" },
  de: { above: "oben", below: "unten", onPage: "auf Seite {page}" },
  en: { above: "above", below: "below", onPage: "on page {page}" },
  es: { above: "arriba", below: "abajo", onPage: "en la página {page}" },
  fi: { above: "yllä", below: "alla", onPage: "sivulla {page}" },
  fr: { above: "ci-dessus", below: "ci-dessous", onPage: "page {page}" },
  he: { above: "למעלה", below: "למטה", onPage: "בעמוד {page}" },
  hi: { above: "ऊपर", below: "नीचे", onPage: "पृष्ठ {page} पर" },
  id: { above: "di atas", below: "di bawah", onPage: "di halaman {page}" },
  it: { above: "sopra", below: "sotto", onPage: "a pagina {page}" },
  ja: { above: "上", below: "下", onPage: "{page} ページ" },
  ko: { above: "위", below: "아래", onPage: "{page}페이지" },
  nb: { above: "ovenfor", below: "nedenfor", onPage: "på side {page}" },
  nl: { above: "boven", below: "onder", onPage: "op pagina {page}" },
  no: { above: "ovenfor", below: "nedenfor", onPage: "på side {page}" },
  pl: { above: "powyżej", below: "poniżej", onPage: "na stronie {page}" },
  pt: { above: "acima", below: "abaixo", onPage: "na página {page}" },
  ru: { above: "выше", below: "ниже", onPage: "на странице {page}" },
  sk: { above: "vyššie", below: "nižšie", onPage: "na strane {page}" },
  sv: { above: "ovan", below: "nedan", onPage: "på sidan {page}" },
  tr: { above: "yukarıda", below: "aşağıda", onPage: "sayfa {page}" },
  zh: { above: "上方", below: "下方", onPage: "第 {page} 页" },
} as const satisfies Record<string, RelativePositionLabels>;

export type SupportedPositionLanguage = keyof typeof RELATIVE_POSITION_LABELS;

const isSupportedLanguage = (tag: string): tag is SupportedPositionLanguage =>
  Object.hasOwn(RELATIVE_POSITION_LABELS, tag);

/** Extract the primary BCP-47 language subtag from an OOXML `w:lang` value. */
export function primaryLanguageSubtag(language: string | undefined): string {
  if (!language) return "en";
  const normalized = language.trim().toLowerCase().replace(/_/gu, "-");
  const primary = normalized.split("-").at(0) ?? "";
  return primary || "en";
}

/** Return the relative-position label set for `language`, defaulting to English. */
export function getRelativePositionLabels(
  language: string | undefined,
): RelativePositionLabels {
  const primary = primaryLanguageSubtag(language);
  return isSupportedLanguage(primary)
    ? RELATIVE_POSITION_LABELS[primary]
    : RELATIVE_POSITION_LABELS.en;
}

export type FormatRelativePositionOptions = {
  language: string | undefined;
  relation: "above" | "below" | "onPage";
  formattedPage?: string;
};

/**
 * Format a relative position label for `REF \p` or `PAGEREF \p`.
 * Replaces every `{page}` placeholder in the `onPage` template.
 */
export function formatRelativePosition({
  language,
  relation,
  formattedPage,
}: FormatRelativePositionOptions): string {
  const labels = getRelativePositionLabels(language);
  if (relation === "above") return labels.above;
  if (relation === "below") return labels.below;
  return labels.onPage.replaceAll("{page}", formattedPage ?? "");
}
