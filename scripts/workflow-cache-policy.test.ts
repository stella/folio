import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { scanTestTimeout } from "../test/scan-timeout";

setDefaultTimeout(scanTestTimeout(30_000));

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const events = (on: unknown): string[] => {
  if (typeof on === "string") return [on];
  if (Array.isArray(on))
    return on.filter((event): event is string => typeof event === "string");
  return isRecord(on) ? Object.keys(on) : [];
};

const hasPublishToken = (workflow: unknown, job: unknown) => {
  if (!isRecord(job)) return false;
  const permissions =
    job["permissions"] ??
    (isRecord(workflow) ? workflow["permissions"] : undefined);
  if (typeof permissions === "string") return permissions !== "read-all";
  return (
    isRecord(permissions) &&
    ["id-token", "contents", "packages"].some(
      (key) =>
        permissions[key] === "write" ||
        (typeof permissions[key] === "string" &&
          permissions[key].includes("${{")),
    )
  );
};

const hasArtifactStep = (job: unknown, operation: string) =>
  isRecord(job) &&
  Array.isArray(job["steps"]) &&
  job["steps"].some(
    (step: unknown) =>
      isRecord(step) &&
      typeof step["uses"] === "string" &&
      step["uses"].startsWith(`actions/${operation}-artifact@`),
  );

// Protect the full dependency chain of a publishing token. Artifact readers
// can consume uploads without a needs edge, so include those producers too.
const publishingJobNames = (workflow: unknown) => {
  if (!isRecord(workflow) || !isRecord(workflow["jobs"]))
    return new Set<string>();
  const jobs = workflow["jobs"];
  const protectedJobs = new Set(
    Object.keys(jobs).filter((name) => hasPublishToken(workflow, jobs[name])),
  );
  const pending = [...protectedJobs];
  while (pending.length > 0) {
    const name = pending.pop();
    if (name === undefined) continue;
    const job = jobs[name];
    if (!isRecord(job)) continue;
    const needs = job["needs"];
    const dependencies = Array.isArray(needs)
      ? needs.filter(
          (dependency): dependency is string => typeof dependency === "string",
        )
      : [];
    if (typeof needs === "string") dependencies.push(needs);
    if (hasArtifactStep(job, "download")) {
      dependencies.push(
        ...Object.keys(jobs).filter((candidate) =>
          hasArtifactStep(jobs[candidate], "upload"),
        ),
      );
    }
    if (hasArtifactStep(job, "upload")) {
      dependencies.push(
        ...Object.keys(jobs).filter((candidate) =>
          hasArtifactStep(jobs[candidate], "download"),
        ),
      );
    }
    for (const dependency of dependencies) {
      if (protectedJobs.has(dependency)) continue;
      if (!isRecord(jobs[dependency])) continue;
      protectedJobs.add(dependency);
      pending.push(dependency);
    }
  }
  return protectedJobs;
};

/** The repository's own Bun setup, at the root checkout or a nested one. */
const LOCAL_BUN_SETUP = /^\.\/(?:[\w.-]+\/)*\.github\/actions\/bun$/u;
const isLocalBunSetup = (uses: unknown): uses is string =>
  typeof uses === "string" && LOCAL_BUN_SETUP.test(uses);
const localInput = (step: Record<string, unknown>, name: string) =>
  isRecord(step["with"]) ? step["with"][name] : undefined;

const cacheProblems = (workflow: unknown): string[] => {
  if (!isRecord(workflow) || !isRecord(workflow["jobs"]))
    panic("Invalid workflow jobs");
  const defaultScope = events(workflow["on"]).some((event) =>
    ["workflow_run", "pull_request_target"].includes(event),
  );
  const publishing = publishingJobNames(workflow);
  return Object.entries(workflow["jobs"]).flatMap(([name, job]) => {
    if (!isRecord(job)) panic(`Invalid job ${name}`);
    if (typeof job["uses"] === "string") return [];
    if (!Array.isArray(job["steps"])) panic(`Missing steps in ${name}`);
    const steps = job["steps"].map((step: unknown) => {
      if (!isRecord(step)) panic(`Invalid step in ${name}`);
      return step;
    });
    const protectedInstall =
      defaultScope ||
      publishing.has(name) ||
      steps.some((step) => {
        const uses = step["uses"];
        return (
          uses === "./.github/actions/safe-chain" ||
          (isLocalBunSetup(uses) &&
            (localInput(step, "install-cache") ?? "none") === "none") ||
          (typeof uses === "string" &&
            /(?:oven-sh\/setup-bun|stella\/\.github\/actions\/setup-bun-cached)@/u.test(
              uses,
            ) &&
            isRecord(step["with"]) &&
            step["with"]["no-cache"] === true)
        );
      });
    return steps.flatMap((step) => {
      const uses = typeof step["uses"] === "string" ? step["uses"] : "";
      const inputs = isRecord(step["with"]) ? step["with"] : {};
      const problems: string[] = [];
      if (!protectedInstall && uses.startsWith("oven-sh/setup-bun@")) {
        problems.push(
          `${name}: raw Bun setup needs the shared install-cache action`,
        );
      }
      if (
        protectedInstall &&
        isLocalBunSetup(uses) &&
        localInput(step, "install-cache") === "actions"
      ) {
        problems.push(
          `${name}: shared install cache changes protected download policy`,
        );
      }
      if (
        (defaultScope || publishing.has(name)) &&
        isLocalBunSetup(uses) &&
        localInput(step, "binary-cache") !== "read-only"
      ) {
        problems.push(
          `${name}: a protected job restores the Bun binary cache read-only`,
        );
      }
      if (protectedInstall && uses.includes("setup-bun-cached@")) {
        problems.push(
          `${name}: shared install cache changes protected download policy`,
        );
      }
      if (/^actions\/cache(?:\/[^@]+)?@/u.test(uses)) {
        const cachePath = inputs["path"];
        if (
          typeof cachePath === "string" &&
          cachePath.includes(".bun/install/cache")
        ) {
          problems.push(
            protectedInstall
              ? `${name}: install cache changes protected download policy`
              : `${name}: Bun install cache belongs to the shared action`,
          );
        }
      }
      if (
        uses.startsWith("rharkor/caching-for-turbo@") &&
        inputs["server-port"] !== "0"
      ) {
        problems.push(`${name}: Turbo cache server needs server-port: "0"`);
      }
      return problems;
    });
  });
};

const raw = { uses: "oven-sh/setup-bun@fixture" };
const BUN_SETUP_ACTION = ".github/actions/bun/action.yml";
const cached = { uses: "stella/.github/actions/setup-bun-cached@fixture" };

test("ordinary jobs use the cache owner and preserve protected runtime setup", () => {
  expect(cacheProblems({ jobs: { fixture: { steps: [raw] } } })).toHaveLength(
    1,
  );
  expect(cacheProblems({ jobs: { fixture: { steps: [cached] } } })).toEqual([]);
  for (const on of [
    "workflow_run",
    ["pull_request_target"],
    { workflow_run: {} },
  ]) {
    expect(cacheProblems({ on, jobs: { fixture: { steps: [raw] } } })).toEqual(
      [],
    );
    expect(
      cacheProblems({ on, jobs: { fixture: { steps: [cached] } } }),
    ).toHaveLength(1);
  }
  for (const protection of [
    [{ uses: "./.github/actions/safe-chain" }],
    [{ ...raw, with: { "no-cache": true } }],
  ]) {
    expect(
      cacheProblems({ jobs: { fixture: { steps: [...protection, raw] } } }),
    ).toEqual([]);
    expect(
      cacheProblems({ jobs: { fixture: { steps: [...protection, cached] } } }),
    ).toHaveLength(1);
  }
  expect(
    cacheProblems({
      jobs: { fixture: { steps: [{ ...cached, with: { "no-cache": true } }] } },
    }),
  ).toHaveLength(1);
});

test("the repository's Bun setup restores read-only in protected jobs and keeps their install policy", () => {
  const local = (inputs: Record<string, string>) => ({
    uses: "./.github/actions/bun",
    with: inputs,
  });
  const nested = { ...local({}), uses: "./base/.github/actions/bun" };
  // Ordinary jobs: either install policy, and the binary cache read-write.
  for (const step of [local({}), local({ "install-cache": "actions" })])
    expect(cacheProblems({ jobs: { fixture: { steps: [step] } } })).toEqual([]);
  // A job keeping its own download policy takes no shared install cache.
  expect(
    cacheProblems({
      jobs: {
        fixture: {
          steps: [
            { uses: "./.github/actions/safe-chain" },
            local({ "install-cache": "actions" }),
          ],
        },
      },
    }),
  ).toHaveLength(1);
  for (const on of ["workflow_run", ["pull_request_target"]]) {
    for (const step of [local({}), nested])
      expect(
        cacheProblems({ on, jobs: { fixture: { steps: [step] } } }),
      ).toEqual([
        "fixture: a protected job restores the Bun binary cache read-only",
      ]);
    expect(
      cacheProblems({
        on,
        jobs: { fixture: { steps: [local({ "binary-cache": "read-only" })] } },
      }),
    ).toEqual([]);
  }
  expect(
    cacheProblems({
      jobs: {
        publish: {
          permissions: { contents: "write" },
          steps: [local({})],
        },
      },
    }),
  ).toHaveLength(1);
});

test("the cache owner replaces per-job download caches while other caches stay independent", () => {
  for (const uses of [
    "actions/cache@fixture",
    "actions/cache/restore@fixture",
    "actions/cache/save@fixture",
  ]) {
    expect(
      cacheProblems({
        jobs: {
          fixture: {
            steps: [{ uses, with: { path: "~/.bun/install/cache" } }],
          },
        },
      }),
    ).toHaveLength(1);
    expect(
      cacheProblems({
        jobs: {
          fixture: { steps: [{ uses, with: { path: ".cache/corpus" } }] },
        },
      }),
    ).toEqual([]);
  }
});

test("Turbo cache servers request an available port", () => {
  const uses = "rharkor/caching-for-turbo@fixture";
  for (const port of [undefined, "41230", 0]) {
    expect(
      cacheProblems({
        jobs: { fixture: { steps: [{ uses, with: { "server-port": port } }] } },
      }),
    ).toHaveLength(1);
  }
  expect(
    cacheProblems({
      jobs: { fixture: { steps: [{ uses, with: { "server-port": "0" } }] } },
    }),
  ).toEqual([]);
});

test("every committed workflow and composite action follows the shared cache policy", () => {
  const root = fileURLToPath(new URL("../", import.meta.url));
  const workflows = [
    ...new Bun.Glob(".github/workflows/*.{yml,yaml}").scanSync({ cwd: root }),
  ];
  expect(workflows.length).toBeGreaterThan(0);
  const problems = workflows.flatMap((file) =>
    cacheProblems(Bun.YAML.parse(readFileSync(`${root}/${file}`, "utf8"))).map(
      (problem) => `${file}: ${problem}`,
    ),
  );
  for (const file of new Bun.Glob(
    ".github/actions/**/action.{yml,yaml}",
  ).scanSync({ cwd: root })) {
    // The Bun setup action owns the binary and install caches it moves.
    if (file === BUN_SETUP_ACTION) continue;
    const action: unknown = Bun.YAML.parse(
      readFileSync(`${root}/${file}`, "utf8"),
    );
    if (!isRecord(action) || !isRecord(action["runs"]))
      panic(`Invalid action ${file}`);
    if (action["runs"]["using"] !== "composite") continue;
    problems.push(
      ...cacheProblems({
        jobs: { composite: { steps: action["runs"]["steps"] } },
      }).map((problem) => `${file}: ${problem}`),
    );
  }
  expect(problems).toEqual([]);
});

test("the guard rejects reverting every committed shared setup to raw Bun setup", () => {
  const root = fileURLToPath(new URL("../", import.meta.url));
  let mutations = 0;
  for (const file of new Bun.Glob(".github/workflows/*.{yml,yaml}").scanSync({
    cwd: root,
  })) {
    const workflow: unknown = Bun.YAML.parse(
      readFileSync(`${root}/${file}`, "utf8"),
    );
    if (!isRecord(workflow) || !isRecord(workflow["jobs"]))
      panic(`Invalid workflow ${file}`);
    for (const [name, job] of Object.entries(workflow["jobs"])) {
      if (!isRecord(job) || !Array.isArray(job["steps"])) continue;
      for (const [index, step] of job["steps"].entries()) {
        if (!isRecord(step) || typeof step["uses"] !== "string") continue;
        if (
          !step["uses"].startsWith(
            "stella/.github/actions/setup-bun-cached@",
          ) &&
          !(
            isLocalBunSetup(step["uses"]) &&
            localInput(step, "install-cache") === "actions"
          )
        )
          continue;
        const steps = job["steps"].map(
          (candidate: unknown, candidateIndex: number) =>
            candidateIndex === index ? { ...step, uses: raw.uses } : candidate,
        );
        expect(
          cacheProblems({
            ...workflow,
            jobs: { ...workflow["jobs"], [name]: { ...job, steps } },
          }),
        ).toContain(
          `${name}: raw Bun setup needs the shared install-cache action`,
        );
        mutations += 1;
      }
    }
  }
  expect(mutations).toBeGreaterThan(0);
});

test("publishing tokens and their artifact chain reject cached Bun setup", () => {
  const rawSetup = {
    uses: "oven-sh/setup-bun@fixture",
    with: { "bun-version-file": "package.json" },
  };
  const cachedSetup = {
    ...rawSetup,
    uses: "stella/.github/actions/setup-bun-cached@fixture",
  };
  for (const permission of ["contents", "packages", "id-token"]) {
    expect(
      cacheProblems({
        jobs: {
          publish: {
            permissions: { [permission]: "write" },
            steps: [cachedSetup],
          },
        },
      }),
    ).toHaveLength(1);
    expect(
      cacheProblems({
        jobs: {
          publish: {
            permissions: { [permission]: "write" },
            steps: [rawSetup],
          },
        },
      }),
    ).toEqual([]);
  }
  expect(
    cacheProblems({
      permissions: "write-all",
      jobs: { publish: { steps: [cachedSetup] } },
    }),
  ).toHaveLength(1);
  expect(
    cacheProblems({
      permissions: { contents: "write" },
      jobs: {
        ordinary: { permissions: { contents: "read" }, steps: [cachedSetup] },
      },
    }),
  ).toEqual([]);
  for (const needs of ["verify", ["verify"]]) {
    const workflow = {
      jobs: {
        build: {
          steps: [cachedSetup, { uses: "actions/upload-artifact@fixture" }],
        },
        verify: { needs: "build", steps: [] },
        publish: { permissions: { "id-token": "write" }, needs, steps: [] },
        ordinary: { steps: [cachedSetup] },
      },
    };
    expect(cacheProblems(workflow)).toHaveLength(1);
    workflow.jobs.build.steps[0] = rawSetup;
    expect(cacheProblems(workflow)).toEqual([]);
  }
  const consumers = {
    jobs: {
      build: {
        permissions: { contents: "write" },
        steps: [rawSetup, { uses: "actions/upload-artifact@fixture" }],
      },
      externalPublish: {
        steps: [cachedSetup, { uses: "actions/download-artifact@fixture" }],
      },
    },
  };
  expect(cacheProblems(consumers)).toHaveLength(1);
  const artifacts = {
    jobs: {
      build: {
        steps: [cachedSetup, { uses: "actions/upload-artifact@fixture" }],
      },
      publish: {
        permissions: { packages: "write" },
        steps: [{ uses: "actions/download-artifact@fixture" }],
      },
    },
  };
  expect(cacheProblems(artifacts)).toHaveLength(1);
});

const PLAYWRIGHT_ACTION = "./.github/actions/playwright-deps";
const PLAYWRIGHT_ACTION_FILE = ".github/actions/playwright-deps/action.yml";

// Browsers and their system packages come from one cached owner, so no job
// downloads them on its own and a slow package mirror cannot eat its budget.
const directPlaywrightInstalls = (
  label: string,
  steps: readonly unknown[],
): string[] =>
  steps.flatMap((step) =>
    isRecord(step) &&
    typeof step["run"] === "string" &&
    /\bplaywright\s+install\b/u.test(step["run"])
      ? [`${label}: install Playwright through ${PLAYWRIGHT_ACTION}`]
      : [],
  );

const jobSteps = (workflow: unknown): [string, unknown[]][] => {
  if (!isRecord(workflow) || !isRecord(workflow["jobs"]))
    panic("Invalid workflow jobs");
  return Object.entries(workflow["jobs"]).flatMap(([name, job]) =>
    isRecord(job) && Array.isArray(job["steps"])
      ? [[name, job["steps"]] satisfies [string, unknown[]]]
      : [],
  );
};

test("a Playwright install outside the shared action is rejected", () => {
  for (const run of [
    "bunx playwright install --with-deps chromium",
    "sudo apt-get update\nnpx playwright install chromium webkit",
  ]) {
    expect(directPlaywrightInstalls("fixture", [{ run }])).toHaveLength(1);
  }
  expect(
    directPlaywrightInstalls("fixture", [
      { uses: PLAYWRIGHT_ACTION },
      { run: "bunx playwright test --project=chromium" },
    ]),
  ).toEqual([]);
});

test("every committed job installs Playwright through the shared action", () => {
  const root = fileURLToPath(new URL("../", import.meta.url));
  const problems: string[] = [];
  let shared = 0;
  for (const file of new Bun.Glob(".github/workflows/*.{yml,yaml}").scanSync({
    cwd: root,
  })) {
    const workflow: unknown = Bun.YAML.parse(
      readFileSync(`${root}/${file}`, "utf8"),
    );
    for (const [name, steps] of jobSteps(workflow)) {
      problems.push(...directPlaywrightInstalls(`${file}: ${name}`, steps));
      shared += steps.filter(
        (step) => isRecord(step) && step["uses"] === PLAYWRIGHT_ACTION,
      ).length;
    }
  }
  for (const file of new Bun.Glob(
    ".github/actions/**/action.{yml,yaml}",
  ).scanSync({ cwd: root })) {
    if (file === PLAYWRIGHT_ACTION_FILE) continue;
    const action: unknown = Bun.YAML.parse(
      readFileSync(`${root}/${file}`, "utf8"),
    );
    if (!isRecord(action) || !isRecord(action["runs"]))
      panic(`Invalid action ${file}`);
    const steps = action["runs"]["steps"];
    if (Array.isArray(steps))
      problems.push(...directPlaywrightInstalls(file, steps));
  }
  expect(problems).toEqual([]);
  expect(shared).toBeGreaterThan(0);
});

// The shared action is the only place that downloads browsers, so it carries
// the bound: one install step, a limit per attempt and a single retry. A job
// that uses it leaves room for both attempts within its own timeout.
const boundedInstallProblems = (action: unknown): string[] => {
  if (!isRecord(action) || !isRecord(action["runs"]))
    return ["the action has no runs mapping"];
  const steps = action["runs"]["steps"];
  const installs = Array.isArray(steps)
    ? steps.filter(
        (step): step is Record<string, unknown> =>
          isRecord(step) &&
          typeof step["run"] === "string" &&
          /\bplaywright\s+install\b/u.test(step["run"]),
      )
    : [];
  if (installs.length !== 1)
    return [`expected one install step, found ${installs.length}`];
  const [install] = installs;
  const env = install?.["env"];
  const seconds = isRecord(env) ? Number(env["ATTEMPT_SECONDS"]) : Number.NaN;
  const grace = isRecord(env) ? Number(env["KILL_GRACE_SECONDS"]) : Number.NaN;
  const run = String(install?.["run"]);
  const problems: string[] = [];
  if (!Number.isInteger(seconds) || seconds <= 0)
    problems.push("the install step sets no ATTEMPT_SECONDS");
  if (!Number.isInteger(grace) || grace <= 0)
    problems.push("the install step sets no KILL_GRACE_SECONDS");
  if ((run.match(/^\s*attempt\s*$/gmu) ?? []).length !== 1)
    problems.push("the install retries other than exactly once");
  if (!/^\s*if attempt; then$/mu.test(run))
    problems.push("the install does not start with one bounded attempt");
  if (!/kill -TERM -- "-\$install"/u.test(run))
    problems.push("the limit does not stop the attempt's process group");
  return problems;
};

const attemptMinutes = (action: unknown): number => {
  if (!isRecord(action) || !isRecord(action["runs"])) return Number.NaN;
  const steps = action["runs"]["steps"];
  const install = Array.isArray(steps)
    ? steps.find(
        (step) =>
          isRecord(step) &&
          isRecord(step["env"]) &&
          step["env"]["ATTEMPT_SECONDS"],
      )
    : undefined;
  return isRecord(install) && isRecord(install["env"])
    ? (Number(install["env"]["ATTEMPT_SECONDS"]) +
        Number(install["env"]["KILL_GRACE_SECONDS"])) /
        60
    : Number.NaN;
};

const readPlaywrightAction = (): unknown =>
  Bun.YAML.parse(
    readFileSync(
      fileURLToPath(new URL(`../${PLAYWRIGHT_ACTION_FILE}`, import.meta.url)),
      "utf8",
    ),
  );

test("the shared action bounds each install attempt and retries once", () => {
  const action = readPlaywrightAction();
  expect(boundedInstallProblems(action)).toEqual([]);
  const broken = structuredClone(action);
  if (!isRecord(broken) || !isRecord(broken["runs"]))
    panic("Invalid Playwright action");
  const steps = broken["runs"]["steps"];
  if (!Array.isArray(steps)) panic("Invalid Playwright action steps");
  // The clone is this test's own copy, so the install step is edited in place.
  for (const step of steps) {
    if (!isRecord(step) || !isRecord(step["env"])) continue;
    if (!("ATTEMPT_SECONDS" in step["env"])) continue;
    delete step["env"]["ATTEMPT_SECONDS"];
    step["run"] = "bunx playwright install chromium";
  }
  expect(boundedInstallProblems(broken)).toEqual([
    "the install step sets no ATTEMPT_SECONDS",
    "the install retries other than exactly once",
    "the install does not start with one bounded attempt",
    "the limit does not stop the attempt's process group",
  ]);
});

test("every job that installs Playwright has room for both attempts", () => {
  const minutes = attemptMinutes(readPlaywrightAction());
  expect(minutes).toBeGreaterThan(0);
  const root = fileURLToPath(new URL("../", import.meta.url));
  const tight: string[] = [];
  for (const file of new Bun.Glob(".github/workflows/*.{yml,yaml}").scanSync({
    cwd: root,
  })) {
    const workflow: unknown = Bun.YAML.parse(
      readFileSync(`${root}/${file}`, "utf8"),
    );
    if (!isRecord(workflow) || !isRecord(workflow["jobs"])) continue;
    for (const [name, job] of Object.entries(workflow["jobs"])) {
      if (!isRecord(job) || !Array.isArray(job["steps"])) continue;
      const installs = job["steps"].some(
        (step) => isRecord(step) && step["uses"] === PLAYWRIGHT_ACTION,
      );
      if (installs && !(Number(job["timeout-minutes"]) > 2 * minutes))
        tight.push(`${file}: ${name}`);
    }
  }
  expect(tight).toEqual([]);
});

const MAIN_REF = "github.ref == 'refs/heads/main'";

// Actions caches saved by a pull request or merge queue run are readable by
// that ref alone and push the shared copies on main out of the repository's
// quota. These small ones have no copy on main to restore instead.
const BRANCH_SAVED_CACHES: Readonly<Record<string, string>> = {
  "cargo-hawk": "built from source, and no job on main builds it",
  "stella-source-lint": "built from source once per pinned revision",
  "bun-binary": "only after a Bun version change, before main has the copy",
};

const branchSaveProblems = (
  label: string,
  steps: readonly unknown[],
): string[] =>
  steps.flatMap((step) => {
    if (!isRecord(step) || typeof step["uses"] !== "string") return [];
    const inputs = isRecord(step["with"]) ? step["with"] : {};
    if (step["uses"].includes("/setup-bun-cached@")) {
      return inputs["save"] === false ||
        inputs["save"] === `\${{ ${MAIN_REF} }}`
        ? []
        : [`${label}: save the Bun install cache on main only`];
    }
    if (!/^actions\/cache(?:\/save)?@/u.test(step["uses"])) return [];
    const key = String(inputs["key"]);
    if (Object.keys(BRANCH_SAVED_CACHES).some((name) => key.includes(name)))
      return [];
    const condition = String(step["if"] ?? "");
    return condition.split(" && ").includes(MAIN_REF) &&
      !condition.includes("||")
      ? []
      : [`${label}: save ${key} on main only`];
  });

const isBranchTriggered = (workflow: unknown) =>
  isRecord(workflow) &&
  events(workflow["on"]).some((event) =>
    ["pull_request", "merge_group"].includes(event),
  );

test("a cache save outside main is rejected", () => {
  const save = (condition?: string) => ({
    uses: "actions/cache/save@fixture",
    ...(condition === undefined ? {} : { if: condition }),
    with: { key: "browsers" },
  });
  for (const step of [
    save(),
    save("steps.cache.outputs.cache-hit != 'true'"),
    save(`${MAIN_REF} || github.event_name == 'merge_group'`),
    { uses: "actions/cache@fixture", with: { key: "browsers" } },
    cached,
    { ...cached, with: { save: "true" } },
  ])
    expect(branchSaveProblems("fixture", [step])).toHaveLength(1);
  for (const step of [
    save(`${MAIN_REF} && steps.cache.outputs.cache-hit != 'true'`),
    { uses: "actions/cache/restore@fixture", with: { key: "browsers" } },
    { ...cached, with: { save: `\${{ ${MAIN_REF} }}` } },
  ])
    expect(branchSaveProblems("fixture", [step])).toEqual([]);
});

test("pull request and merge queue runs save no cache that belongs on main", () => {
  const root = fileURLToPath(new URL("../", import.meta.url));
  const read = (file: string): unknown =>
    Bun.YAML.parse(readFileSync(`${root}/${file}`, "utf8"));
  const problems: string[] = [];
  for (const file of new Bun.Glob(".github/workflows/*.{yml,yaml}").scanSync({
    cwd: root,
  })) {
    const workflow = read(file);
    if (!isBranchTriggered(workflow)) continue;
    for (const [name, steps] of jobSteps(workflow))
      problems.push(...branchSaveProblems(`${file}: ${name}`, steps));
  }
  for (const file of new Bun.Glob(
    ".github/actions/**/action.{yml,yaml}",
  ).scanSync({ cwd: root })) {
    const action = read(file);
    if (!isRecord(action) || !isRecord(action["runs"]))
      panic(`Invalid action ${file}`);
    const steps = action["runs"]["steps"];
    if (Array.isArray(steps)) problems.push(...branchSaveProblems(file, steps));
  }
  expect(problems).toEqual([]);
});

test("the Playwright caches on main are filled from main's own code", () => {
  const root = fileURLToPath(new URL("../", import.meta.url));
  const read = (file: string): unknown =>
    Bun.YAML.parse(readFileSync(`${root}/${file}`, "utf8"));
  // These events run on main's ref for a pull request, so a save would count
  // as main's.
  for (const file of new Bun.Glob(".github/workflows/*.{yml,yaml}").scanSync({
    cwd: root,
  })) {
    const workflow = read(file);
    if (
      !isRecord(workflow) ||
      !events(workflow["on"]).some((event) =>
        ["workflow_run", "pull_request_target", "issue_comment"].includes(
          event,
        ),
      )
    )
      continue;
    for (const [name, steps] of jobSteps(workflow))
      expect([
        `${file}: ${name}`,
        steps.some(
          (step) => isRecord(step) && step["uses"] === PLAYWRIGHT_ACTION,
        ),
      ]).toEqual([`${file}: ${name}`, false]);
  }
  const fill = read(".github/workflows/playwright-cache.yml");
  if (!isRecord(fill) || !isRecord(fill["on"]) || !isRecord(fill["jobs"]))
    panic("Invalid Playwright cache workflow");
  expect(Object.keys(fill["on"]).toSorted()).toEqual([
    "push",
    "workflow_dispatch",
  ]);
  expect(fill["on"]["push"]).toMatchObject({ branches: ["main"] });
  expect(fill["permissions"]).toEqual({ contents: "read" });
  for (const job of Object.values(fill["jobs"]))
    expect(job).toMatchObject({ if: MAIN_REF });
});
