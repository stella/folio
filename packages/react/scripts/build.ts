import { resolve } from "node:path";

import { FOLIO_LOCALES } from "@stll/folio-core/i18n/messages/locales";

import {
  emittedDeclaration,
  pruneDeclarations,
} from "../../../scripts/lib/prune-declarations";

/**
 * The public toolbar gets an output file of its own, and the index refers to
 * that file. The editor loads its toolbar on demand; a bar bundled into the
 * index would load with every host.
 */
const TOOLBAR_FILE = "./components/FormattingBar.js";
const INDEX = resolve("src/index.ts");

const entrypoints = [
  "src/index.ts",
  "src/dialogs.ts",
  "src/i18n/messages.ts",
  ...[...FOLIO_LOCALES, "locales"].map(
    (locale) => `src/i18n/messages/${locale}.ts`,
  ),
];

await Bun.build({
  entrypoints: [...entrypoints, "src/components/FormattingBar.tsx"],
  root: "src",
  outdir: "dist",
  target: "browser",
  packages: "external",
  splitting: true,
  // Consumer bundlers rename chunks. Their runtime owns module preloading.
  modulePreload: false,
  dts: true,
  reactCompiler: true,
  // build-css.ts publishes styles separately. Even CSS from external peers
  // must disappear from the JS so Node can import every entry point.
  plugins: [
    {
      name: "folio-toolbar-own-file",
      setup(build) {
        build.onResolve(
          { filter: /^\.\/components\/FormattingBar$/ },
          ({ importer }) =>
            importer === INDEX
              ? { path: TOOLBAR_FILE, external: true }
              : undefined,
        );
      },
    },
    {
      name: "folio-strip-css-imports",
      setup(build) {
        build.onResolve({ filter: /\.css$/ }, ({ path }) => ({
          path,
          namespace: "folio-style",
        }));
        build.onLoad({ filter: /.*/, namespace: "folio-style" }, () => ({
          contents: "",
          loader: "js",
        }));
      },
    },
  ],
});

pruneDeclarations(entrypoints.map(emittedDeclaration));
