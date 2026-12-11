/** Register fonts embedded in a document with the browser font set. */

import {
  buildEmbeddedFontFamilyMap,
  type EmbeddedFont,
  extractEmbeddedFonts,
} from "@stll/folio-core/fonts/embeddedFonts";

import { getDocumentFontSet, registerFontFace } from "./fontFaces";

/** Result of registering a document's embedded fonts with the browser. */
export type LoadedEmbeddedFonts = {
  /** The `FontFace` handles that loaded successfully, for later cleanup. */
  faces: FontFace[];
  /**
   * Original DOCX font name (`w:font w:name`) → the per-document scoped
   * family it was registered under (never the raw name — see
   * `@stll/folio-core/fonts/embeddedFonts`). Callers activate this with
   * the editor-owned layout session so the
   * document's own runs keep resolving to their embedded face.
   */
  familyMap: ReadonlyMap<string, string>;
};

const EMPTY_LOADED_EMBEDDED_FONTS: LoadedEmbeddedFonts = {
  faces: [],
  familyMap: new Map(),
};

/**
 * Extract and register embedded faces from a raw document buffer. Extraction
 * and individual face failures are best-effort: rendering falls back to the
 * normal CSS font stack instead of failing the document load.
 */
export async function loadEmbeddedFontFaces(
  buffer: ArrayBuffer,
): Promise<LoadedEmbeddedFonts> {
  const fontSet = getDocumentFontSet();
  if (!fontSet) {
    return EMPTY_LOADED_EMBEDDED_FONTS;
  }

  let fonts: EmbeddedFont[];
  try {
    fonts = await extractEmbeddedFonts(buffer);
  } catch {
    return EMPTY_LOADED_EMBEDDED_FONTS;
  }

  const results = await Promise.all(
    fonts.map(async (font) => {
      // `font.family` is already the per-document scoped name, never the raw
      // DOCX name (see `@stll/folio-core/fonts/embeddedFonts`).
      const face = await registerFontFace(fontSet, font.family, font.bytes, {
        weight: String(font.weight),
        style: font.style,
      });
      return { font, face };
    }),
  );

  // Isolate failed faces: if any face of a family fails to load, drop sibling
  // faces of that family so CSS font matching falls back to the class fallback
  // face instead of substituting another weight of the same family.
  const failedFamilies = new Set<string>();
  for (const { font, face } of results) {
    if (face === null) {
      failedFamilies.add(font.originalFamily.toLowerCase());
    }
  }

  const loaded: FontFace[] = [];
  const survivingFonts: EmbeddedFont[] = [];
  for (const { font, face } of results) {
    if (face === null) {
      continue;
    }
    if (failedFamilies.has(font.originalFamily.toLowerCase())) {
      fontSet.delete(face);
      continue;
    }
    loaded.push(face);
    survivingFonts.push(font);
  }

  return {
    faces: loaded,
    familyMap: buildEmbeddedFontFamilyMap(survivingFonts),
  };
}
