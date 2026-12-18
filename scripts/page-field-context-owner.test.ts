import { expect, setDefaultTimeout, test } from "bun:test";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";

import { scanTestTimeout } from "../test/scan-timeout";

setDefaultTimeout(scanTestTimeout(30_000));

// The page a field is painted on reaches it through `layoutPageFieldContext`
// alone, so every painter reads the same page number, format, page counts and
// running headings. Building one by hand starts from the page's logical
// number.
const OWNER = "packages/core/src/fields/paintedFieldText.ts";
const HAND_BUILT = /pageNumber:\s*[^,}\n]*\.logicalNumber\b/u;
const repo = resolve(import.meta.dir, "..");

const sources = (): string[] =>
  ["packages", "scripts", "tests"].flatMap((root) =>
    [
      ...new Bun.Glob("**/*.{ts,tsx,mts,vue}").scanSync({
        cwd: resolve(repo, root),
        onlyFiles: true,
      }),
    ]
      .filter(
        (file) =>
          !file.includes("node_modules/") && !file.split("/").includes("dist"),
      )
      .map((file) => `${root}/${file}`),
  );

test("only layoutPageFieldContext builds a page's field context", () => {
  // This file spells the pattern in its own samples.
  const builders = sources().filter(
    (file) =>
      resolve(repo, file) !== import.meta.path &&
      HAND_BUILT.test(readFileSync(resolve(repo, file), "utf8")),
  );
  expect(builders).toEqual([OWNER]);
});

test("the guard recognises a hand-built page field context", () => {
  expect(
    HAND_BUILT.test("{ pageNumber: page.logicalNumber, totalPages }"),
  ).toBe(true);
  expect(HAND_BUILT.test("pageNumber: pages[0]?.logicalNumber")).toBe(true);
  expect(HAND_BUILT.test("pageNumber: context.pageNumber")).toBe(false);
});
