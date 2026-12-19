import { describe, expect, setDefaultTimeout, test } from "bun:test";
import {
  existsSync,
  linkSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { scanTestTimeout } from "../test/scan-timeout";
import {
  INSTALL_SCOPES,
  installedPackageBytes,
  isInstallScope,
  prunedLockChanges,
  scopeInstall,
} from "./ci-scoped-install";
import {
  installFrozenRepositoryDependencies,
  settleRepositoryLockfile,
} from "./clean-room-install";
import { moduleReferences, parseSourceModule } from "./lib/oxc-ast";

setDefaultTimeout(scanTestTimeout(30_000));

const root = path.resolve(import.meta.dir, "..");
type JobSteps = {
  steps: {
    run?: string;
    uses?: string;
    with?: { "no-cache"?: unknown; "install-cache"?: unknown };
  }[];
};
const checkScopedJobs = (jobs: Record<string, JobSteps>) => {
  for (const scope of Object.keys(INSTALL_SCOPES)) {
    const steps = jobs[scope]?.steps;
    if (steps === undefined)
      throw new TypeError(`Missing scoped job: ${scope}`);
    expect(
      steps.filter(
        (step) => step.run === `bun scripts/ci-scoped-install.ts ${scope}`,
      ),
    ).toHaveLength(1);
    for (const step of steps) {
      expect(step.run ?? "").not.toMatch(/bun\s+(?:install|ci)\b/u);
      expect(step.uses ?? "").not.toContain("setup-bun-cached");
      if (step.uses?.startsWith("oven-sh/setup-bun@"))
        expect(step.with?.["no-cache"]).toBe(true);
      if (step.uses === "./.github/actions/bun")
        expect(step.with?.["install-cache"] ?? "none").toBe("none");
    }
  }
};

describe("scoped CI environments", () => {
  test("invalid release ages fail before starting an install", () => {
    const fixture = mkdtempSync(path.join(tmpdir(), "folio-ci-policy-"));
    try {
      for (const age of [
        "nan",
        "+nan",
        "-nan",
        "inf",
        "+inf",
        "-inf",
        "0",
        "-1",
        "1.5",
        "9007199254740992.0",
        '"1"',
        "true",
      ]) {
        writeFileSync(
          path.join(fixture, "bunfig.toml"),
          `[install]\nminimumReleaseAge = ${age}\n`,
        );
        for (const install of [
          installFrozenRepositoryDependencies,
          settleRepositoryLockfile,
        ])
          expect(() => install(fixture)).toThrow(
            "Repository installs require the release-age policy",
          );
      }
    } finally {
      rmSync(fixture, { recursive: true, force: true });
    }
  });
  test("package size is invariant under shared links and excludes workspace sources", () => {
    const fixture = mkdtempSync(path.join(tmpdir(), "folio-ci-size-"));
    try {
      const modules = path.join(fixture, "node_modules");
      const source = path.join(fixture, "packages", "workspace");
      mkdirSync(modules);
      mkdirSync(source, { recursive: true });
      writeFileSync(path.join(modules, "payload"), "payload");
      const bytes = installedPackageBytes(fixture);
      expect(bytes).toBe(7);
      linkSync(path.join(modules, "payload"), path.join(modules, "shared"));
      symlinkSync(path.join(modules, "payload"), path.join(modules, "alias"));
      writeFileSync(path.join(source, "source.ts"), "workspace source");
      symlinkSync(source, path.join(modules, "workspace"));
      expect(installedPackageBytes(fixture)).toBe(bytes);
      const alias = path.join(fixture, "root-alias");
      symlinkSync(fixture, alias);
      expect(installedPackageBytes(alias)).toBe(bytes);
    } finally {
      rmSync(fixture, { recursive: true, force: true });
    }
  });
  test("every scoped job uses its environment without restoring the full workspace cache", () => {
    const jobs: Record<string, JobSteps> = {};
    for (const file of new Bun.Glob(".github/workflows/*.{yml,yaml}").scanSync({
      cwd: root,
    })) {
      const workflow = Bun.YAML.parse(
        readFileSync(path.join(root, file), "utf8"),
      );
      for (const scope of Object.keys(INSTALL_SCOPES)) {
        const job = workflow.jobs?.[scope];
        if (job === undefined) continue;
        expect(jobs[scope], `Duplicate scoped job: ${scope}`).toBeUndefined();
        jobs[scope] = job;
      }
    }
    checkScopedJobs(jobs);
    for (const scope of Object.keys(INSTALL_SCOPES)) {
      for (const invalidStep of [
        { run: "bun install --frozen-lockfile" },
        { uses: "stella/.github/actions/setup-bun-cached@fixture" },
        { uses: "oven-sh/setup-bun@fixture", with: { "no-cache": false } },
        {
          uses: "./.github/actions/bun",
          with: { "install-cache": "actions" },
        },
      ]) {
        const invalid = structuredClone(jobs);
        invalid[scope].steps.push(invalidStep);
        expect(() => checkScopedJobs(invalid)).toThrow();
      }
    }
  });

  test("source-consuming environments retain root dependencies the specs and their helpers import", () => {
    const manifest = JSON.parse(
      readFileSync(path.join(root, "package.json"), "utf8"),
    );
    const rootDependencies = new Set(Object.keys(manifest.devDependencies));
    const imports = new Map<string, string>();
    // Every spec, and every repository helper a spec loads at run time
    // through relative imports: a package one of those helpers imports must
    // be installed wherever the specs load. Workspace sources declare their
    // own dependencies.
    const specs = [
      ...new Bun.Glob("tests/**/*.{ts,tsx,mts,cts}").scanSync({ cwd: root }),
    ];
    const reached = new Set(specs);
    const pending = [...specs];
    const resolveHelper = (from: string, specifier: string) => {
      const base = path.join(path.dirname(from), specifier);
      const stem = base.replace(/\.[cm]?jsx?$/u, "");
      return [
        base,
        ...[".ts", ".tsx", ".mts", ".cts"].flatMap((extension) => [
          `${stem}${extension}`,
          path.join(base, `index${extension}`),
        ]),
      ].find(
        (candidate) =>
          /\.[cm]?tsx?$/u.test(candidate) &&
          existsSync(path.join(root, candidate)),
      );
    };
    for (let file = pending.pop(); file !== undefined; file = pending.pop()) {
      const isSpec = file.startsWith("tests/");
      const source = readFileSync(path.join(root, file), "utf8");
      for (const { specifier, typeOnly } of moduleReferences(
        parseSourceModule(file, source).program,
      )) {
        if (specifier.startsWith(".")) {
          if (typeOnly) continue;
          const helper = resolveHelper(file, specifier);
          if (
            helper === undefined ||
            helper.startsWith("..") ||
            /^(?:packages|node_modules)\//u.test(helper) ||
            reached.has(helper)
          )
            continue;
          reached.add(helper);
          pending.push(helper);
          continue;
        }
        if (!isSpec && typeOnly) continue;
        const name = specifier.startsWith("@")
          ? specifier.split("/").slice(0, 2).join("/")
          : specifier.split("/").at(0);
        if (name !== undefined && rootDependencies.has(name))
          imports.set(name, file);
      }
    }
    expect(reached.has("test/property-testing.ts")).toBe(true);
    expect(imports.size).toBeGreaterThan(0);
    for (const [scope, profile] of Object.entries(INSTALL_SCOPES)) {
      if (profile.workspaces === "none") continue;
      if (!isInstallScope(scope))
        throw new TypeError(`Unknown install scope: ${scope}`);
      const projected = JSON.parse(
        scopeInstall(scope, root).files.get("package.json") ?? "",
      );
      for (const [name, file] of imports)
        expect(
          projected.devDependencies[name],
          `${scope}: ${file} imports ${name}`,
        ).toBe(manifest.devDependencies[name]);
    }
  });

  test("all projections retain source pins, overrides and complete workspace references", () => {
    const original = Bun.JSONC.parse(
      readFileSync(path.join(root, "bun.lock"), "utf8"),
    );
    const check = (scope: keyof typeof INSTALL_SCOPES) => {
      const { files } = scopeInstall(scope, root);
      const projected = Bun.JSONC.parse(files.get("bun.lock") ?? "");
      const manifest = JSON.parse(files.get("package.json") ?? "");
      expect(projected.overrides).toEqual(original.overrides);
      expect(manifest.devDependencies.binaryen).toBeUndefined();
      expect(projected.workspaces[""].devDependencies).toEqual(
        manifest.devDependencies,
      );
      for (const [name, entry] of Object.entries(projected.packages)) {
        expect(entry).toEqual(original.packages[name]);
      }
      for (const [dir, workspace] of Object.entries(projected.workspaces)) {
        if (dir === "") continue;
        expect(manifest.workspaces).toContain(dir);
        const encoded =
          files.get(`${dir}/package.json`) ??
          readFileSync(path.join(root, dir, "package.json"), "utf8");
        const source = JSON.parse(encoded);
        expect(workspace).toEqual(
          original.workspaces[dir].devDependencies &&
            scope === "browser-discovery"
            ? Object.fromEntries(
                Object.entries(original.workspaces[dir]).filter(
                  ([key]) => key !== "devDependencies",
                ),
              )
            : original.workspaces[dir],
        );
        expect(source.dependencies).toEqual(
          original.workspaces[dir].dependencies,
        );
      }
    };
    for (const scope of Object.keys(INSTALL_SCOPES)) {
      if (!isInstallScope(scope))
        throw new TypeError(`Unknown install scope: ${scope}`);
      check(scope);
    }
  });

  test("missing declared tool and workspace roots fail before any file changes", () => {
    const fixture = mkdtempSync(path.join(tmpdir(), "folio-ci-scope-"));
    try {
      writeFileSync(
        path.join(fixture, "package.json"),
        JSON.stringify({ name: "fixture", devDependencies: {} }),
      );
      writeFileSync(
        path.join(fixture, "bun.lock"),
        JSON.stringify({
          workspaces: { "": { name: "fixture" } },
          packages: {},
        }),
      );
      expect(() => scopeInstall("ci-plan", fixture)).toThrow(
        "Undeclared scoped dependency",
      );
      const manifest = JSON.parse(
        readFileSync(path.join(root, "package.json"), "utf8"),
      );
      writeFileSync(
        path.join(fixture, "package.json"),
        JSON.stringify(manifest),
      );
      expect(() => scopeInstall("browser-discovery", fixture)).toThrow(
        "check-lockfile-trust.ts --write",
      );
      writeFileSync(
        path.join(fixture, "bun.lock"),
        JSON.stringify({
          workspaces: { "": { name: "fixture" } },
          packages: {},
          trustedDependencies: manifest.trustedDependencies,
        }),
      );
      expect(() => scopeInstall("browser-discovery", fixture)).toThrow(
        "Unknown workspace",
      );
    } finally {
      rmSync(fixture, { recursive: true, force: true });
    }
  });
});

describe("settled scoped lockfile", () => {
  const entry = (id: string, deps: Record<string, string> = {}) =>
    [id, "", { dependencies: deps }, "sha512-x"] as [string, ...unknown[]];
  const lock = (packages: Record<string, [string, ...unknown[]]>) => ({
    workspaces: { "": { name: "root", devDependencies: { b: "1", a: "1" } } },
    packages,
  });
  const before = lock({
    a: entry("a@1.0.0", { y: "^1" }),
    fsevents: entry("fsevents@2.3.3"),
    "playwright/fsevents": entry("fsevents@2.3.2"),
    unused: entry("unused@1.0.0"),
  });

  test("removing unreached packages and re-hoisting a locked copy pass", () => {
    const after = lock({
      a: entry("a@1.0.0", { y: "^1" }),
      fsevents: entry("fsevents@2.3.2"),
    });
    after.workspaces[""].devDependencies = { a: "1", b: "1" };
    expect(prunedLockChanges(before, after)).toEqual([]);
  });

  test("a new or re-resolved package and a changed field fail", () => {
    const resolved = lock({ a: entry("a@1.1.0", { y: "^1" }) });
    expect(prunedLockChanges(before, resolved)).toEqual(["re-resolved a"]);
    const added = lock({ ...before.packages, extra: entry("extra@1.0.0") });
    expect(prunedLockChanges(before, added)).toEqual(["re-resolved extra"]);
    const widened = lock(before.packages);
    widened.workspaces[""].devDependencies = { a: "2", b: "1" };
    expect(prunedLockChanges(before, widened)).toEqual(["changed workspaces"]);
  });

  test("scoped settling only drops patches for pruned package versions", () => {
    const original = {
      ...before,
      patchedDependencies: {
        "fsevents@2.3.3": "patches/fsevents-new.patch",
        "fsevents@2.3.2": "patches/fsevents-old.patch",
      },
    };
    const after = lock({ fsevents: entry("fsevents@2.3.2") });
    expect(
      prunedLockChanges(original, {
        ...after,
        patchedDependencies: {
          "fsevents@2.3.2": "patches/fsevents-old.patch",
        },
      }),
    ).toEqual([]);
    for (const patches of [
      {},
      { "fsevents@2.3.2": "patches/other.patch" },
      original.patchedDependencies,
    ])
      expect(
        prunedLockChanges(original, { ...after, patchedDependencies: patches }),
      ).toEqual(["changed patchedDependencies"]);
  });
});
