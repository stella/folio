import { describe, expect, test } from "bun:test";

import { runtimePackages, specifierPackage } from "./runtime-packages";

describe("specifierPackage", () => {
  test.each([
    ["vue", "vue"],
    ["use-intl/core", "use-intl"],
    ["@stll/folio-core", "@stll/folio-core"],
    ["@stll/folio-core/prosemirror/documentEdit", "@stll/folio-core"],
    ["prosemirror-state", "prosemirror-state"],
    ["3d-view/scene", "3d-view"],
  ])("%s names %s", (specifier, name) => {
    expect(specifierPackage(specifier)).toBe(name);
  });

  test.each([
    "./ui",
    "../core/src/index",
    "/abs/path.js",
    "node:path",
    "\0rolldown/runtime.js",
    "\0plugin-vue:export-helper",
    "@scope",
    "@scope/",
    "@/alias",
    "C:\\work\\node_modules\\vue",
  ])("%s names no package", (specifier) => {
    expect(specifierPackage(specifier)).toBeNull();
  });
});

test("runtime packages are the dependencies and peers, not dev tools", () => {
  expect([
    ...runtimePackages({
      dependencies: { "use-intl": "4.0.0", "better-result": "3.0.1" },
      peerDependencies: { react: "^19.0.0", "use-intl": "4.0.0" },
    }),
  ]).toEqual(["use-intl", "better-result", "react"]);
  expect(runtimePackages({}).size).toBe(0);
});
