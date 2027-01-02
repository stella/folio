import { createRequire } from "node:module";

await Bun.write(
  "dist/hidden-editor.css",
  Bun.file("src/prosemirror/plugins/hiddenEditorLayoutWindow.css"),
);
await Bun.write(
  "dist/toolbar-overlay.css",
  Bun.file("src/styles/toolbar-overlay.css"),
);

// wasm-bindgen resolves the Wasm sibling against the glue module's own URL.
for (const name of ["text_shaper.js", "text_shaper_bg.wasm"]) {
  await Bun.write(`dist/generated/${name}`, Bun.file(`src/generated/${name}`));
}

// #hyphen is private to the package and must stay usable without dev dependencies.
await Bun.build({
  entrypoints: [createRequire(import.meta.url).resolve("hyphen")],
  target: "browser",
  outdir: "dist/internal",
  naming: "hyphen.js",
  minify: true,
});
