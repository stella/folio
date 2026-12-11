/**
 * Registers a document's embedded fonts with the browser via the `FontFace`
 * API, so runs render in their authored faces instead of the fallback stack.
 *
 * The extraction + de-obfuscation is done headlessly in `@stll/folio-core`;
 * this module only performs the DOM registration and cleanup. Faces are kept as
 * `FontFace` handles so the caller can remove them on document change/unmount,
 * preventing one document's embedded family from bleeding into the next.
 */

import {
  buildEmbeddedFontFamilyMap,
  type EmbeddedFont,
  extractEmbeddedFonts,
} from "@stll/folio-core/fonts/embeddedFonts";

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

export function getDocumentFontSet(): FontFaceSet | null {
  if (typeof document === "undefined" || !("fonts" in document)) {
    return null;
  }
  return document.fonts;
}

/**
 * Register one font face on the document font set, best-effort. Returns the
 * loaded `FontFace`, or `null` when construction throws (invalid family or
 * descriptor) or the binary/URL fails to load (malformed / subsetted). Shared
 * by the embedded-document-font and host-provided-font (`fonts` prop) paths so
 * both skip a bad face identically instead of throwing.
 */
export async function registerFontFace(
  fontSet: FontFaceSet,
  family: string,
  source: string | BufferSource,
  descriptors: FontFaceDescriptors,
): Promise<FontFace | null> {
  let face: FontFace;
  try {
    // `new FontFace` throws synchronously (SyntaxError) on an invalid family
    // or descriptor; `fontSet.add` can reject a face too. Skip on failure.
    face = new FontFace(family, source, descriptors);
    fontSet.add(face);
  } catch {
    return null;
  }
  const ready = await face.load().then(
    () => true,
    () => false,
  );
  if (ready) {
    return face;
  }
  fontSet.delete(face);
  return null;
}

/**
 * Extract, register, and load the embedded font faces from a raw `.docx`
 * buffer. No-op (returns `[]`) outside a DOM or when the document has no
 * embedded fonts. Returns the `FontFace` handles that loaded successfully;
 * faces the browser rejects (malformed/subsetted binaries) are dropped so the
 * run falls back to the CSS font stack.
 */
export async function loadEmbeddedFontFaces(
  buffer: ArrayBuffer,
): Promise<LoadedEmbeddedFonts> {
  const fontSet = getDocumentFontSet();
  if (!fontSet) {
    return EMPTY_LOADED_EMBEDDED_FONTS;
  }

  // Embedded fonts are best-effort: a corrupt/oversized package makes unzip
  // throw. Never let that break rendering — fall back to the CSS font stack.
  let fonts: EmbeddedFont[];
  try {
    fonts = await extractEmbeddedFonts(buffer);
  } catch {
    return EMPTY_LOADED_EMBEDDED_FONTS;
  }
  if (fonts.length === 0) {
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

  // Isolate failed faces: if any face of a family fails to load (for example
  // Regular), drop all sibling faces of that family (such as Bold) from the
  // font set and family map so CSS font matching falls back to the class
  // fallback face rather than substituting another weight of the same family.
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

/** Remove previously registered faces from the document font set. */
export function removeFontFaces(faces: readonly FontFace[]): void {
  const fontSet = getDocumentFontSet();
  if (!fontSet) {
    return;
  }
  for (const face of faces) {
    fontSet.delete(face);
  }
}
