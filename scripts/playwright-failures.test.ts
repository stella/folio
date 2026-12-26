import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { readFileSync } from "node:fs";
import path from "node:path";

import { assertProperty, propertyTestTimeout } from "../test/property-testing";
import {
  playwrightFailureFindings,
  unmarkedPlaywrightFailures,
} from "./fuzz-failure-issues";
import {
  hostPathNames,
  playwrightFailures,
  repositoryPath,
} from "./playwright-failures";

const repoRoot = path.join(import.meta.dir, "..");
const paths = { repoRoot, rootDir: "." };
const fixture = (name: string): string =>
  readFileSync(
    path.join(import.meta.dir, "fixtures/playwright-failures", name),
    "utf8",
  );
// The same run, reported by checkouts at different absolute paths.
const CI_HOST = fixture("ci-host.log");
const BUILD_HOST = fixture("build-host.log");

test("a Playwright report's failed tests are read by spec file, project and title", () => {
  expect(playwrightFailures(BUILD_HOST, paths)).toEqual([
    {
      file: "tests/parity/find-replace.spec.ts",
      project: "parity",
      title: "find and replace › replaces every match [react]",
      line: 41,
      message:
        "Error: ENOENT: no such file or directory, open 'tests/parity/replacement.docx'",
    },
    {
      file: "tests/parity/mount.spec.ts",
      project: "parity",
      title: "mount › renders the document [vue]",
      line: 12,
      message:
        "Error: expect(received).toBe(expected) // Object.is equality\nExpected: 3\nReceived: 2",
    },
  ]);
});

test("a colored report from another checkout reads as the same failures", () => {
  expect(playwrightFailures(CI_HOST, paths)).toEqual(
    playwrightFailures(BUILD_HOST, paths),
  );
});

test("the same failure from two checkouts files to one issue each", () => {
  const signatures = (log: string) =>
    playwrightFailureFindings(playwrightFailures(log, paths), paths).map(
      ({ record }) => ({
        fingerprint: record.marker.fingerprint,
        signature: record.marker.cause?.signature,
      }),
    );
  const ciHost = signatures(CI_HOST);
  expect(ciHost).toHaveLength(2);
  expect(new Set(ciHost.map(({ signature }) => signature)).size).toBe(2);
  expect(signatures(BUILD_HOST)).toEqual(ciHost);
});

test("a Playwright failure replays by its project and location", () => {
  const [finding] = playwrightFailureFindings(
    playwrightFailures(BUILD_HOST, paths),
    paths,
  );
  expect(finding?.record.marker.test).toBe(
    "tests/parity/find-replace.spec.ts::[parity] › find and replace › replaces every match [react]",
  );
  expect(finding?.record.marker.repro).toBe(
    "bunx playwright test --project='parity' 'tests/parity/find-replace.spec.ts:41'",
  );
  const [nested] = playwrightFailureFindings(
    [
      {
        file: "packages/editor-web/tests/e2e/open.spec.ts",
        project: null,
        title: "opens",
        line: 3,
        message: "Error: failed",
      },
    ],
    { rootDir: "packages/editor-web" },
  );
  expect(nested?.record.marker.repro).toBe(
    "bunx playwright test --config='packages/editor-web' 'packages/editor-web/tests/e2e/open.spec.ts:3'",
  );
});

test("a test moved within its spec keeps its issue", () => {
  const moved = BUILD_HOST.replaceAll(
    "find-replace.spec.ts:41:3",
    "find-replace.spec.ts:57:3",
  );
  const fingerprints = (log: string) =>
    playwrightFailureFindings(playwrightFailures(log, paths), paths).map(
      ({ record }) => record.marker.fingerprint,
    );
  expect(fingerprints(moved)).toEqual(fingerprints(BUILD_HOST));
});

test("a spec path printed from a config's rootDir is named from the repository", () => {
  expect(repositoryPath("tests\\parity\\mount.spec.ts", paths)).toBe(
    "tests/parity/mount.spec.ts",
  );
  expect(
    repositoryPath("../tests/parity/mount.spec.ts", { rootDir: "scripts" }),
  ).toBe("tests/parity/mount.spec.ts");
  // A relative path keeps its directories, whatever their tail names.
  expect(repositoryPath("missing/package.json", paths)).toBe(
    "missing/package.json",
  );
});

test("host paths outside a checkout keep only their file name, and URLs stay", () => {
  const log = [
    "at /srv/ci/folio/scripts/../tests/parity/mount.spec.ts:3:1",
    "open '/srv/ci/folio/tests/parity/missing.docx'",
    "open '/tmp/scripts/out.docx'",
    "open '/var/folders/xx/T/folio-1/out.docx'",
    "read /usr/lib/node_modules/typescript/package.json",
    "goto http://127.0.0.1:4200/packages/core/src/index.ts",
    "GET /packages/core/package.json",
    "read /srv/app/node_modules/pkg/scripts/playwright-failures.ts",
    "import file:///srv/ci/folio/scripts/playwright-failures.ts",
    "import file:///C:/runner/folio/scripts/playwright-failures.ts",
    "cwd /srv/ci/folio",
    "at /folio/scripts/playwright-failures.ts:1:1",
    "open D:\\folio\\tests\\parity\\missing.docx",
  ].join("\n");
  expect(hostPathNames(log, repoRoot)(log).split("\n")).toEqual([
    "at tests/parity/mount.spec.ts:3:1",
    "open 'tests/parity/missing.docx'",
    "open '<host>/out.docx'",
    "open '<host>/out.docx'",
    "read <host>/package.json",
    "goto http://127.0.0.1:4200/packages/core/src/index.ts",
    // Never the filesystem root as a checkout, nor an installed package.
    "GET <host>/package.json",
    "read <host>/playwright-failures.ts",
    "import file://scripts/playwright-failures.ts",
    "import file://scripts/playwright-failures.ts",
    "cwd .",
    // A checkout on one drive names nothing on another.
    "at scripts/playwright-failures.ts:1:1",
    "open <host>/missing.docx",
  ]);
});

test(
  "any checkout's absolute path to a repository file names that file",
  async () => {
    const files = [
      "tests/parity/find-replace.spec.ts",
      "scripts/playwright-failures.ts",
      "packages/core/package.json",
    ];
    // Directory names no repository root holds.
    const directory = fc
      .stringMatching(/^[a-z][a-z0-9_-]{0,11}$/u)
      .map((name) => `host-${name}`);
    await assertProperty(
      fc.property(
        fc.array(directory, { minLength: 1, maxLength: 6 }),
        fc.constantFrom(...files),
        fc.boolean(),
        (checkout, file, windows) => {
          const absolute = windows
            ? `C:\\${[...checkout, ...file.split("/")].join("\\")}`
            : `/${[...checkout, file].join("/")}`;
          const line = `at ${absolute}:1:1`;
          expect(hostPathNames(line, repoRoot)(line)).toBe(`at ${file}:1:1`);
        },
      ),
      {
        numRuns: 200,
        id: "absolute Playwright paths name the repository file",
      },
    );
  },
  propertyTestTimeout(5_000),
);

test("an interrupted test is not filed, and a retry ends its message", () => {
  const log = [
    "  1) [parity] › tests/parity/mount.spec.ts:12:5 › mount › renders ────",
    "",
    "    Error: first",
    "",
    "    Retry #1 ───",
    "",
    "    Error: second",
    "",
    "  2) [parity] › tests/parity/find-replace.spec.ts:41:3 › replaces ────",
    "",
    "    Error: Test was interrupted.",
    "",
    "  1 failed",
    "    [parity] › tests/parity/mount.spec.ts:12:5 › mount › renders ──────",
    "  1 interrupted",
    "    [parity] › tests/parity/find-replace.spec.ts:41:3 › replaces ──────",
  ].join("\n");
  expect(
    playwrightFailures(log, paths).map(({ file, message }) => ({
      file,
      message,
    })),
  ).toEqual([{ file: "tests/parity/mount.spec.ts", message: "Error: first" }]);
});

test("a report without a failed test lists none", () => {
  expect(
    playwrightFailures(
      "Running 1 test using 1 worker\n·\n  1 passed (38.3s)",
      paths,
    ),
  ).toEqual([]);
  expect(
    playwrightFailures(
      "(fail) b > times out [5000.00ms]\n 0 pass\n 1 fail",
      paths,
    ),
  ).toEqual([]);
});

test("a spec that logged a FOLIO_FAILURE marker leaves its failure to the marker", () => {
  const marker = `FOLIO_FAILURE ${JSON.stringify({
    fingerprint: "0123456789abcdef",
    test: "Four-host saved semantics",
    seed: 7,
    repro:
      "PROPERTY_TEST_SEED=7 bunx playwright test --project=parity-fuzzer tests/parity/mount.spec.ts --workers=1",
    path: null,
    assertion: "differs",
  })}`;
  expect(
    unmarkedPlaywrightFailures(`${marker}\n${BUILD_HOST}`, paths).map(
      ({ file }) => file,
    ),
  ).toEqual(["tests/parity/find-replace.spec.ts"]);
});
