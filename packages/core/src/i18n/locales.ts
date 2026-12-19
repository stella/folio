import { FOLIO_LOCALES, type FolioLocale } from "./messages/locales";

const FOLIO_LOCALE_SET = new Set<string>(FOLIO_LOCALES);

export const isFolioLocale = (locale: string): locale is FolioLocale =>
  FOLIO_LOCALE_SET.has(locale);

export const resolveFolioLocale = (locale: string): FolioLocale => {
  if (isFolioLocale(locale)) return locale;
  try {
    // Canonicalize case and strip extensions before dropping the region.
    const { baseName, language } = new Intl.Locale(locale);
    if (isFolioLocale(baseName)) return baseName;
    return isFolioLocale(language) ? language : "en";
  } catch {
    // Intl.Locale rejects malformed input.
    return "en";
  }
};
