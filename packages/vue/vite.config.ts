import vue from "@vitejs/plugin-vue";
import { isAbsolute, relative, resolve } from "node:path";
import { defineConfig } from "vite";
import dts from "vite-plugin-dts";

import { FOLIO_LOCALES } from "@stll/folio-core/i18n/messages/locales";

import {
  runtimePackages,
  specifierPackage,
} from "../../scripts/lib/runtime-packages";
import { scopedEditorCssPlugin } from "../../scripts/lib/scoped-editor-css-plugin";
import manifest from "./package.json";

// Library build for @stll/folio-vue. Vite because the package
// ships .vue SFCs that need the @vitejs/plugin-vue compiler step — the rest of
// the monorepo builds plain .ts with Bun. Every package the manifest declares
// stays external, and the build fails on loading any file outside this
// package, so the dist carries only its own code, as Bun's builds do.
const external = runtimePackages(manifest);

/** Whether a module id names a file of this package; virtual ids start with NUL. */
const ownModule = (id: string): boolean => {
  if (id.startsWith("\0")) return true;
  const path = relative(__dirname, id.split("?", 1)[0] ?? id);
  return (
    !path.startsWith("..") &&
    !isAbsolute(path) &&
    !/(?:^|[\\/])node_modules[\\/]/u.test(path)
  );
};

export default defineConfig({
  plugins: [
    {
      name: "folio-declared-packages-only",
      load(id) {
        if (!ownModule(id))
          this.error(
            `${id} would be bundled; declare its package in dependencies or peerDependencies`,
          );
      },
    },
    vue(),
    scopedEditorCssPlugin(),
    dts({
      processor: "vue",
      include: ["src/**/*"],
      // Keep type-level conformance tests and test fixtures out of the
      // published tarball.
      exclude: [
        "src/**/__tests__/**",
        "src/**/__fixtures__/**",
        "src/**/*.test-d.ts",
        "src/**/*.test.ts",
      ],
      // Pin the entry root so multi-entry builds flatten declarations to
      // dist/index.d.ts + dist/ui.d.ts (auto-detect drifts to a parent dir
      // once core's workspace types enter the graph).
      entryRoot: "src",
      // Keep the workspace package name (`@stll/folio-core`) intact in
      // published declarations instead of rewriting to `../../core/src/*`.
      pathsToAliases: false,
      // `.d.ts.map` points at source .ts files absent from the tarball.
      compilerOptions: { declarationMap: false },
    }),
  ],
  build: {
    lib: {
      // Keep public subpaths backed by real JS chunks so consumers can import
      // composables/plugin APIs without dragging in the full editor shell.
      entry: {
        index: resolve(__dirname, "src/index.ts"),
        ui: resolve(__dirname, "src/ui.ts"),
        composables: resolve(__dirname, "src/composables/index.ts"),
        dialogs: resolve(__dirname, "src/components/dialogs/index.ts"),
        styles: resolve(__dirname, "src/styles/index.ts"),
        messages: resolve(__dirname, "src/i18n/messages.ts"),
        ...Object.fromEntries(
          [...FOLIO_LOCALES, "locales"].map((locale) => [
            `messages/${locale}`,
            resolve(__dirname, `src/i18n/messages/${locale}.ts`),
          ]),
        ),
      },
      formats: ["es", "cjs"],
      fileName: (format, entryName) =>
        `${entryName}.${format === "es" ? "js" : "cjs"}`,
      cssFileName: "folio-vue",
    },
    rollupOptions: {
      external: (id) => external.has(specifierPackage(id) ?? ""),
    },
    emptyOutDir: true,
  },
});
