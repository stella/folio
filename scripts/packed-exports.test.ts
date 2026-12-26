import { expect, test } from "bun:test";

import {
  publicEntries,
  publicFiles,
  unreachedDeclarations,
} from "./lib/packed-exports";

test("every packed wildcard target is exercised, including CJS and declarations", () => {
  const exports = {
    ".": {
      types: "./dist/index.d.ts",
      import: "./dist/index.js",
      require: "./dist/index.cjs",
    },
    "./*": {
      types: "./dist/*.d.ts",
      import: "./dist/*.js",
      require: "./dist/*.cjs",
    },
    "./internal/*": null,
    "./private": null,
    "./editor.css": "./dist/editor.css",
  };
  const files = [
    "dist/index.js",
    "dist/index.cjs",
    "dist/index.d.ts",
    "dist/nested/public.js",
    "dist/nested/public.cjs",
    "dist/nested/public.d.ts",
    "dist/private.js",
    "dist/internal/hidden.js",
    "dist/editor.css",
  ];
  const entries = publicEntries({ name: "@example/editor", exports, files });
  expect(entries.map(({ specifier }) => specifier)).toEqual([
    "@example/editor",
    "@example/editor/editor.css",
    "@example/editor/index",
    "@example/editor/nested/public",
  ]);
  expect(entries.filter(({ cjs }) => cjs)).toHaveLength(3);
  expect(entries.filter(({ types }) => types)).toHaveLength(3);
  expect(entries.filter(({ asset }) => asset)).toHaveLength(1);
});

test("exact exports and more specific patterns override broad wildcard exports", () => {
  const entries = publicEntries({
    name: "example",
    exports: {
      "./*": { import: "./dist/*.js" },
      "./messages/*": { import: "./dist/i18n/*.js" },
      "./messages/en": null,
    },
    files: ["dist/messages/en.js", "dist/i18n/en.js", "dist/i18n/cs.js"],
  });
  expect(entries.map(({ specifier }) => specifier)).toEqual([
    "example/i18n/cs",
    "example/i18n/en",
    "example/messages/cs",
  ]);
});

test("plain JavaScript exports remain public even without a types condition", () => {
  const entries = publicEntries({
    name: "example",
    exports: {
      ".": "./index.js",
      "./commonjs": "./commonjs.cjs",
    },
    files: ["index.js", "commonjs.cjs"],
  });
  expect(entries.map(({ specifier }) => specifier)).toEqual([
    "example",
    "example/commonjs",
  ]);
  expect(entries.every(({ asset }) => !asset)).toBe(true);
  expect(
    entries.find(({ specifier }) => specifier.endsWith("/commonjs"))?.cjs,
  ).toBe(true);
});

test("default ESM targets are exercised by both module loaders", () => {
  const entries = publicEntries({
    name: "example",
    exports: {
      ".": {
        types: "./dist/index.d.ts",
        import: "./dist/index.js",
        default: "./dist/index.js",
      },
    },
    files: ["dist/index.js", "dist/index.d.ts"],
  });
  expect(entries).toEqual([
    { specifier: "example", esm: true, cjs: true, types: true, asset: false },
  ]);
});

test("type-only public exports are resolved by tsc without runtime imports", () => {
  const entries = publicEntries({
    name: "example",
    exports: {
      "./model": { types: "./dist/model.d.ts" },
    },
    files: ["dist/model.d.ts"],
  });
  expect(entries).toEqual([
    {
      specifier: "example/model",
      esm: false,
      cjs: false,
      types: true,
      asset: false,
    },
  ]);
});

test("font, licence and directory exports are files to read, not modules", () => {
  const entries = publicEntries({
    name: "@example/fonts",
    exports: {
      ".": { types: "./dist/index.d.ts", import: "./dist/index.js" },
      "./fonts.css": "./fonts.css",
      "./fonts/*": "./fonts/*",
      "./package.json": "./package.json",
    },
    files: [
      "dist/index.js",
      "dist/index.d.ts",
      "fonts.css",
      "fonts/arimo/LICENSE",
      "fonts/arimo/files/arimo-latin-400-normal.woff2",
      "package.json",
    ],
  });
  expect(
    entries.filter(({ asset }) => !asset).map(({ specifier }) => specifier),
  ).toEqual(["@example/fonts"]);
  expect(entries.map(({ specifier }) => specifier)).toContain(
    "@example/fonts/fonts/arimo/files/arimo-latin-400-normal.woff2",
  );
});

test("public files leave out private modules and keep a target that is missing", () => {
  const files = publicFiles({
    exports: {
      ".": "./src/index.ts",
      "./feature": "./src/feature/index.ts",
      "./messages/*": "./src/i18n/*.gen.ts",
      "./internal/*": null,
      "./secret": null,
      "./*": "./src/*.ts",
    },
    files: [
      "src/index.ts",
      "src/i18n/en.gen.ts",
      "src/internal/hidden.ts",
      "src/internal/deep/hidden.ts",
      "src/secret.ts",
      "src/open.ts",
    ],
  });
  expect(files.toSorted()).toEqual([
    "src/feature/index.ts",
    "src/i18n/en.gen.ts",
    "src/index.ts",
    "src/open.ts",
  ]);
});

test("a shipped declaration that no public entry reaches is named", () => {
  expect(
    unreachedDeclarations({
      shipped: ["/p/dist/a.d.ts", "/p/dist/b.d.mts", "/p/dist/a.js"],
      program: ["/p/dist/a.d.ts", ""],
    }),
  ).toEqual(["/p/dist/b.d.mts"]);
});
