/** Owns browser font registration for one Vue editor instance. */

import { onScopeDispose, type Ref, watch } from "vue";

import { FontFaceLifecycle } from "@stll/folio-core/fonts/FontFaceLifecycle";

import type { FontDefinition } from "../components/DocxEditor/types";
import {
  type LoadedEmbeddedFonts,
  loadEmbeddedFontFaces,
} from "../utils/embeddedFonts";
import { removeFontFaces } from "../utils/fontFaces";
import { loadHostFontFaces } from "../utils/hostFonts";

export type UseFontLifecycleOptions = {
  isReady: Ref<boolean>;
  /** The bytes the current document was loaded from, if any. */
  sourceBuffer: () => ArrayBuffer | null;
  fonts: () => ReadonlyArray<FontDefinition> | undefined;
  remeasure: () => void;
  setEmbeddedFontFamilies: (
    families: ReadonlyMap<string, string> | null,
  ) => void;
};

export type FontLifecycleDependencies = {
  loadEmbedded: (buffer: ArrayBuffer) => Promise<LoadedEmbeddedFonts>;
  loadHost: (
    fonts: ReadonlyArray<FontDefinition> | undefined,
  ) => Promise<FontFace[]>;
  remove: (faces: readonly FontFace[]) => void;
};

const DEFAULT_DEPENDENCIES: FontLifecycleDependencies = {
  loadEmbedded: (buffer) => loadEmbeddedFontFaces(buffer),
  loadHost: (fonts) => loadHostFontFaces(fonts),
  remove: (faces) => removeFontFaces(faces),
};

/**
 * Register document-embedded and host-provided fonts for the lifetime of their
 * sources. Async results from a stale document or prop value are immediately
 * removed, preventing one editor load from leaking faces into the next.
 */
export function useFontLifecycle(
  options: UseFontLifecycleOptions,
  dependencies: FontLifecycleDependencies = DEFAULT_DEPENDENCIES,
): void {
  watch(
    () => (options.isReady.value ? options.sourceBuffer() : null),
    (buffer, _previous, onCleanup) => {
      if (!buffer) {
        return;
      }

      let cancelled = false;
      let registered: FontFace[] = [];
      // Clearing the family map redraws every font run of the view, so only
      // a document that set one clears it.
      let activated = false;
      void dependencies.loadEmbedded(buffer).then(({ faces, familyMap }) => {
        if (cancelled) {
          dependencies.remove(faces);
          return undefined;
        }
        registered = faces;
        if (faces.length === 0 && familyMap.size === 0) {
          return undefined;
        }
        // Activate this document's original→scoped embedded-font family map
        // before `options.remeasure()` invalidates the resolved-font cache,
        // so every run that resolves after this point picks up the scoped
        // family instead of the raw DOCX name — which is never registered on
        // `document.fonts` (see `@stll/folio-core/fonts/embeddedFonts`).
        activated = true;
        options.setEmbeddedFontFamilies(new Map(familyMap));
        options.remeasure();
        return undefined;
      });

      onCleanup(() => {
        cancelled = true;
        dependencies.remove(registered);
        if (activated) options.setEmbeddedFontFamilies(null);
      });
    },
    { immediate: true },
  );

  const hostFonts = new FontFaceLifecycle((faces: readonly FontFace[]) =>
    dependencies.remove(faces),
  );
  const unsubscribe = hostFonts.subscribe(options.remeasure);
  onScopeDispose(() => {
    unsubscribe();
    hostFonts.destroy();
  });

  watch(
    options.fonts,
    (fonts) => {
      if (!fonts || fonts.length === 0) {
        hostFonts.clear();
        return;
      }
      const commit = hostFonts.beginReplacement();
      void dependencies.loadHost(fonts).then(commit);
    },
    { immediate: true },
  );
}
