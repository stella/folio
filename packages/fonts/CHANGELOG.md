# @stll/folio-fonts

## 0.3.1

### Patch Changes

- [#4644](https://github.com/stella/folio/pull/4644) [`bd1ddff`](https://github.com/stella/folio/commit/bd1ddffe7b80be694ab974fad3952e0fa6d81acd) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Use bundled Montserrat faces for documents that request them in the editor and PDF export.

- [#4658](https://github.com/stella/folio/pull/4658) [`4281b32`](https://github.com/stella/folio/commit/4281b3287f8d21e0261c479b02c6e86f3d1312a8) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Use the bundled Montserrat faces for unavailable Verdana text while preserving Verdana line metrics.

## 0.3.0

### Minor Changes

- [#4589](https://github.com/stella/folio/pull/4589) [`331cd5a`](https://github.com/stella/folio/commit/331cd5ae8c106723c9ee6276405448041582048b) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Set Arabic text in Amiri where the document's font carries no Arabic. Its widths follow Times New Roman and Arial, so lines and pages break where they do in those faces.

## 0.2.3

### Patch Changes

- [#4529](https://github.com/stella/folio/pull/4529) [`baa076a`](https://github.com/stella/folio/commit/baa076a3c67e9a90f006d4fa775e878eb2570fcb) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Respect revision protection and refresh bound plain text on open. Improve running headers, note numbering, field visibility, equation and checkbox measurement, table layout, and text font fallback.

## 0.2.2

### Patch Changes

- [#4474](https://github.com/stella/folio/pull/4474) [`7aeea96`](https://github.com/stella/folio/commit/7aeea9690378b9ed077be6ccefcdc2d39c834310) Thanks [@dependabot](https://github.com/apps/dependabot)! - Refresh bundled font catalogue and notices for updated fontsource packages.

## 0.2.1

### Patch Changes

- [#4460](https://github.com/stella/folio/pull/4460) [`dad4e8a`](https://github.com/stella/folio/commit/dad4e8a2e4ac97096124b045e430970f560da970) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Shape variable OpenType faces at their requested `wght` axis coordinate, delegate AAT-only (`morx`/`kerx`/`trak` without `GSUB`/`GPOS`) faces to browser measurement when available, isolate failed font faces so another weight of the same family is never substituted, order glyph fallback stacks by run script, and bundle Caladea 1.002 (`crosextrafonts-20130214`, Apache-2.0) for 1.172 em line height and tabular digits.

## 0.2.0

### Minor Changes

- [#4175](https://github.com/stella/folio/pull/4175) [`0c7b458`](https://github.com/stella/folio/commit/0c7b4580b140791f257053975c7fff29501b9f40) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Characters a bundled face lacks now measure and paint from a face that has them instead of as `.notdef`. Every family falls back to its generic's stand-in (Lato's cut has no `č`, `ř` or `ő`; Arimo has them), then to Noto Sans Symbols 2 (`●`, `■`, `☐`, `✓`) and Noto Sans Math (`≤`, `≠`, `⇒`, `‡`, the narrow no-break space), which `@stll/folio-fonts` now ships with `role: "fallback"` in `FOLIO_FONT_FAMILIES`. The headless measurer, the PDF writer and `fontFaceCss` resolve each code point to the same binary, so `folio render` paints `[●]` in a PDF, PNG or HTML at the width it was laid out with.

## 0.1.0

### Minor Changes

- [#2219](https://github.com/stella/folio/pull/2219) [`2871bf3`](https://github.com/stella/folio/commit/2871bf34755e6e2660fdaed113f397470a2382eb) Thanks [@jan-kubica](https://github.com/jan-kubica)! - New package: the document fonts folio measures and paints with (Carlito, Caladea, Arimo, Tinos, Cousine, Lato, Source Sans 3 and Noto Sans Arabic), shipped as their `.woff2` and `.woff` files with a generated `fonts.css` (`.woff2`, plus the measured subsets' `.woff` as a fallback), a platform-neutral catalogue of every face and file, and a Node reader (`@stll/folio-fonts/node`) for headless layout and PDF export. Each font file under `fonts/` is exported by its path, so a bundler such as Metro can import a face directly. It has no runtime dependencies.
