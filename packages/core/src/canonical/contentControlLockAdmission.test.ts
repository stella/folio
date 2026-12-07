/**
 * Every content-control lock check in the published packages asks one
 * predicate, `contentControlLocksHold`, whether the locks hold the change it
 * judges. The checks are built on docx-core's lock rule, so this guard holds
 * the rule's primitives to the canonical lock guard, which asks the predicate
 * (its property test pins that), and to the editor's ProseMirror spans, whose
 * checks no production module calls.
 */
import { expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import { parseSourceModule } from "../../../../scripts/lib/oxc-ast";

const PACKAGES = path.resolve(import.meta.dir, "../../..");
const PUBLISHED_SOURCES = ["core", "react", "vue", "nuxt", "agents", "cli"];

/** docx-core's lock rule: whoever imports one judges a lock. */
const LOCK_RULE = new Set([
  "contentControlLockAllows",
  "firstLockedControlViolation",
  "lockedControlViolation",
]);
const LOCK_RULE_MODULE = "@stll/docx-core/model";

/** The modules that may read the rule, by package-relative path. */
const RULE_READERS = new Set([
  "core/src/canonical/canonicalLockGuard.ts",
  "core/src/prosemirror/lockedControls.ts",
]);
/** What production modules may take from the ProseMirror spans: a census, not a check. */
const SPAN_CENSUS = new Set(["lockedControlSpans"]);

const isProduction = (file: string) =>
  !/(?:^|\/)__tests__\/|\.test\.tsx?$|\.typecheck\.ts$/u.test(file);

const productionSources = (): string[] =>
  PUBLISHED_SOURCES.flatMap((name) =>
    [...new Bun.Glob(`${name}/src/**/*.{ts,tsx}`).scanSync(PACKAGES)].filter(
      isProduction,
    ),
  ).toSorted();

type Import = { from: string; names: string[] };

const importsOf = (file: string): Import[] => {
  const absolute = path.join(PACKAGES, file);
  const { program } = parseSourceModule(
    absolute,
    readFileSync(absolute, "utf8"),
  );
  return program.body.flatMap((statement) => {
    if (statement.type !== "ImportDeclaration") return [];
    const names = statement.specifiers.map((specifier) =>
      specifier.type === "ImportSpecifier" &&
      specifier.imported.type === "Identifier"
        ? specifier.imported.name
        : "*",
    );
    return [{ from: statement.source.value, names }];
  });
};

test("lock checks in published packages go through the admission predicate", () => {
  const sources = productionSources();
  expect(sources).toContain("core/src/canonical/canonicalLockGuard.ts");
  const strays: string[] = [];
  for (const file of sources)
    for (const { from, names } of importsOf(file)) {
      if (
        from === LOCK_RULE_MODULE &&
        !RULE_READERS.has(file) &&
        names.some((name) => name === "*" || LOCK_RULE.has(name))
      )
        strays.push(`${file} reads the lock rule from ${from}`);
      if (
        /(?:^|\/)prosemirror\/lockedControls$|^\.\/lockedControls$/u.test(
          from,
        ) &&
        names.some((name) => !SPAN_CENSUS.has(name))
      )
        strays.push(`${file} checks locks through ${from}`);
    }
  expect(strays).toEqual([]);
});
