import type { FontInfo, FontTable } from "@stll/docx-core/model";

import { boundedContentIdentity } from "../utils/boundedContentIdentity";
import { canonicalJson } from "../utils/canonicalJson";

type DocumentFontInfo = Readonly<
  Pick<FontInfo, "family" | "pitch"> & {
    latinStyle?: "normal-sans" | "obtuse-square-cove";
    charset?: Readonly<NonNullable<FontInfo["charset"]>>;
  }
>;

export type DocumentFontFacts = OwnedDocumentFontFacts;

const normalizeFontName = (name: string): string => name.trim().toLowerCase();

class OwnedDocumentFontFacts {
  readonly #fontsByName: ReadonlyMap<string, DocumentFontInfo>;
  readonly cacheIdentity: string;

  constructor(fontsByName: Map<string, DocumentFontInfo>) {
    this.#fontsByName = fontsByName;
    this.cacheIdentity = cacheIdentityForEntries(fontsByName);
    Object.freeze(this);
  }

  fontInfoOf(name: string): DocumentFontInfo | undefined {
    return this.#fontsByName.get(normalizeFontName(name));
  }
}

const LATIN_EXTENDED_A = 1 << 2;

// ANSI charset alone also occurs on fonts intended for non-Latin scripts.
// Carry only the supported PANOSE Latin Text styles with corroborating
// OS/2 Unicode coverage into the paragraph cache identity.
const latinStyleOf = (font: FontInfo): DocumentFontInfo["latinStyle"] => {
  const ranges = font.sig?.usb0;
  const panose = font.panose1;
  if (
    !ranges ||
    !/^[0-9a-f]{8}$/iu.test(ranges) ||
    !(Number.parseInt(ranges, 16) & LATIN_EXTENDED_A) ||
    !panose ||
    !/^02[0-9a-f]{18}$/iu.test(panose)
  )
    return undefined;
  switch (panose.slice(2, 4).toUpperCase()) {
    case "0B":
      return "normal-sans";
    case "05":
      return "obtuse-square-cove";
    default:
      return undefined;
  }
};

export const buildDocumentFontFacts = (
  fontTable: FontTable | null | undefined,
): DocumentFontFacts | undefined => {
  if (!fontTable?.fonts.length) {
    return undefined;
  }
  const fontsByName = new Map<string, DocumentFontInfo>();
  for (const font of fontTable.fonts) {
    const latinStyle = latinStyleOf(font);
    for (const name of [font.name, font.altName ?? ""]) {
      const normalized = normalizeFontName(name);
      if (normalized && !fontsByName.has(normalized)) {
        fontsByName.set(
          normalized,
          Object.freeze({
            ...(latinStyle === undefined ? {} : { latinStyle }),
            ...(font.family === undefined ? {} : { family: font.family }),
            ...(font.pitch === undefined ? {} : { pitch: font.pitch }),
            ...(font.charset === undefined
              ? {}
              : { charset: Object.freeze({ ...font.charset }) }),
          }),
        );
      }
    }
  }
  return new OwnedDocumentFontFacts(fontsByName);
};

const cacheIdentityForEntries = (
  facts: ReadonlyMap<string, DocumentFontInfo>,
): string => {
  const entries = [...facts].sort(([left], [right]) => {
    if (left < right) return -1;
    if (left > right) return 1;
    return 0;
  });
  return boundedContentIdentity(canonicalJson(entries));
};

export const documentFontFactsCacheIdentity = (
  facts: DocumentFontFacts | undefined,
): string | undefined => facts?.cacheIdentity;

export const documentFontInfoOf = (
  fontName: string,
  facts: DocumentFontFacts | undefined,
): DocumentFontInfo | undefined => facts?.fontInfoOf(fontName);
