#!/usr/bin/env bun
// CI gate: every root `overrides` pin must satisfy the range each locked
// package and workspace declares for it, unless the break is listed below.
//
// Bun applies an override even when it falls outside a dependent's declared
// range, and `bun install --frozen-lockfile` does not report it. Raising one
// package (prosemirror-view, postcss) can therefore leave an older override
// (prosemirror-model, nanoid) below the new dependent's minimum.

import { join } from "node:path";

type Ranges = Record<string, string>;

type Manifest = {
  dependencies?: Ranges;
  devDependencies?: Ranges;
  optionalDependencies?: Ranges;
  peerDependencies?: Ranges;
};

type Lockfile = {
  overrides?: Ranges;
  workspaces: Record<string, Manifest & { name?: string }>;
  /** `[name@version, registry, manifest, integrity]`; workspace links omit the manifest. */
  packages: Record<string, readonly [string, ...unknown[]]>;
};

/** A deliberate override outside a dependent's range: the dependent's name and the range it declares. */
type IntentionalBreak = { dependent: string; range: string; reason: string };

type IntentionalBreaks = Readonly<Record<string, readonly IntentionalBreak[]>>;

const INTENTIONAL_BREAKS: IntentionalBreaks = {
  "css-what": [
    {
      dependent: "css-select",
      range: "^7.0.0",
      reason:
        "css-what 8.1.0 is the first release that fixes GHSA-4x64-245j-54h4, GHSA-2xp8-p559-r942 and GHSA-9j36-46c5-8qff; 8.0.0 only made it ESM-only",
    },
    {
      dependent: "svgo",
      range: "^7.0.0",
      reason:
        "css-what 8.1.0 is the first release that fixes GHSA-4x64-245j-54h4, GHSA-2xp8-p559-r942 and GHSA-9j36-46c5-8qff; 8.0.0 only made it ESM-only",
    },
  ],
  minimatch: [
    {
      dependent: "@microsoft/api-extractor",
      range: "10.2.3",
      reason:
        "minimatch 11.0.1 is the first release that fixes GHSA-g3hv-75wg-m249",
    },
    {
      dependent: "readdir-glob",
      range: "^10.2.2",
      reason:
        "minimatch 11.0.1 is the first release that fixes GHSA-g3hv-75wg-m249",
    },
  ],
  semver: [
    {
      dependent: "@microsoft/api-extractor",
      range: "~7.7.4",
      reason:
        "semver 7.8.6 is the first 7.x release that fixes GHSA-rfgr-cjwv-66j6",
    },
    {
      dependent: "@rushstack/node-core-library",
      range: "~7.7.4",
      reason:
        "semver 7.8.6 is the first 7.x release that fixes GHSA-rfgr-cjwv-66j6",
    },
    {
      dependent: "@babel/core",
      range: "^6.3.1",
      reason:
        "Babel 7 calls only semver functions that 7.x keeps; one semver 7.8.6 serves every dependent. Remove when no dependent declares ^6.",
    },
    {
      dependent: "@babel/helper-compilation-targets",
      range: "^6.3.1",
      reason:
        "Babel 7 calls only semver functions that 7.x keeps; one semver 7.8.6 serves every dependent. Remove when no dependent declares ^6.",
    },
    {
      dependent: "@babel/helper-create-class-features-plugin",
      range: "^6.3.1",
      reason:
        "Babel 7 calls only semver functions that 7.x keeps; one semver 7.8.6 serves every dependent. Remove when no dependent declares ^6.",
    },
  ],
  tar: [
    {
      dependent: "@mapbox/node-pre-gyp",
      range: "^7.4.0",
      reason:
        "The Bun patch ports node-pre-gyp 2.0.3 to tar 8. Remove both when node-pre-gyp ships tar 8 support.",
    },
  ],
  valibot: [
    {
      dependent: "@stll/conditions",
      range: "1.5.0",
      reason:
        "@stll/conditions pins valibot exactly; one valibot 1.6.0 serves both it and @stll/folio-core. Remove when @stll/conditions declares 1.6.0.",
    },
  ],
};

const DEPENDENCY_FIELDS = [
  "dependencies",
  "devDependencies",
  "optionalDependencies",
  "peerDependencies",
] as const;

type Declaration = { dependent: string; range: string };

const isManifest = (value: unknown): value is Manifest =>
  typeof value === "object" && value !== null && !Array.isArray(value);

/** Strips the version from `name@version`, keeping a scope's leading `@`. */
const packageName = (spec: string): string =>
  spec.slice(0, spec.lastIndexOf("@"));

const declarationsOf = (lock: Lockfile, name: string): Declaration[] => {
  const declarations: Declaration[] = [];
  const collect = (dependent: string, manifest: Manifest) => {
    for (const field of DEPENDENCY_FIELDS) {
      const range = manifest[field]?.[name];
      if (range !== undefined) declarations.push({ dependent, range });
    }
  };
  for (const [path, workspace] of Object.entries(lock.workspaces)) {
    collect(workspace.name ?? (path || "root"), workspace);
  }
  for (const [spec, ...rest] of Object.values(lock.packages)) {
    const manifest = rest.at(1);
    if (isManifest(manifest)) collect(packageName(spec), manifest);
  }
  return declarations;
};

const isSemverRange = (range: string): boolean =>
  !/^(?:workspace|npm|file|link|git|github|https?):/.test(range);

/** Every override outside a declared range that no entry permits, plus every stale entry. */
export const overrideViolations = (
  lock: Lockfile,
  intentional: IntentionalBreaks,
): string[] => {
  const violations: string[] = [];
  const overrides = lock.overrides ?? {};
  for (const [name, version] of Object.entries(overrides)) {
    const allowed = intentional[name] ?? [];
    const used = new Set<IntentionalBreak>();
    for (const { dependent, range } of declarationsOf(lock, name)) {
      if (!isSemverRange(range) || Bun.semver.satisfies(version, range))
        continue;
      const permit = allowed.find(
        (entry) => entry.dependent === dependent && entry.range === range,
      );
      if (permit) {
        used.add(permit);
        continue;
      }
      violations.push(
        `${dependent} declares ${name} ${range}; the override pins ${version}.`,
      );
    }
    for (const entry of allowed) {
      if (used.has(entry)) continue;
      violations.push(
        `${name}: ${entry.dependent} no longer declares ${entry.range} outside the override; remove the intentional break.`,
      );
    }
  }
  for (const name of Object.keys(intentional)) {
    if (!(name in overrides)) {
      violations.push(
        `${name}: intentional break listed without an override; remove it.`,
      );
    }
  }
  return violations;
};

if (import.meta.main) {
  const lock: Lockfile = Bun.JSONC.parse(
    await Bun.file(join(import.meta.dirname, "..", "bun.lock")).text(),
  );
  const violations = overrideViolations(lock, INTENTIONAL_BREAKS);
  for (const violation of violations) console.error(violation);
  if (violations.length > 0) process.exit(1);
  console.log(
    "bun.lock override check: every override satisfies its dependents. OK.",
  );
}
