import { scopeEditorCss } from "./scoped-editor-css";

const STYLESHEET = /\.css(?:$|\?)|[?&]lang\.css(?:$|&)/u;

/**
 * Confines generic editor rules in every stylesheet Vite serves or builds, so
 * the Vue editor has the same rules from its source and from its package. It
 * runs once Vite has inlined a sheet's imports.
 */
export const scopedEditorCssPlugin = () => ({
  name: "folio-scoped-editor-css",
  transform(code: string, id: string) {
    if (!STYLESHEET.test(id)) return null;
    const scoped = scopeEditorCss(code);
    return scoped === code ? null : { code: scoped, map: null };
  },
});
