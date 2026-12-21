import { expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";

import { validateDocxPackage } from "../packages/docx-core/src/validate/docx";
import config from "../playwright.config";

const requireRecord = (value: unknown): Record<string, unknown> => {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    throw new Error("Workflow mapping unavailable");
  }
  return value;
};

const file = "cross-host-flow.spec.ts";

test("cross-host validator resolves from its owning source without a root package dependency", async () => {
  const specPath = resolve("tests/parity", file);
  const source = readFileSync(specPath, "utf8");
  const validatorImport = source
    .match(/import\s*\{\s*validateDocxPackage\s*\}\s*from\s*["']([^"']+)["']/)
    ?.at(1);
  if (!validatorImport)
    throw new Error("Cross-host validator import unavailable");
  expect(validatorImport.startsWith(".")).toBe(true);
  expect(Bun.resolveSync(validatorImport, dirname(specPath))).toBe(
    resolve("packages/docx-core/src/validate/docx.ts"),
  );
  expect(await validateDocxPackage(new Uint8Array())).toMatchObject({
    valid: false,
    code: "invalid_archive",
  });
});

test("random cross-host flow is isolated from deterministic parity and Vue projects", () => {
  const projects = config.projects;
  if (!projects) throw new Error("Playwright projects unavailable");
  const random = projects.find(({ name }) => name === "parity-fuzzer");
  if (!(random?.testMatch instanceof RegExp))
    throw new Error("Random parity project match missing");
  expect(random.testMatch.test(file)).toBe(true);
  for (const name of ["parity", "vue"]) {
    const project = projects.find((candidate) => candidate.name === name);
    if (!(project?.testIgnore instanceof RegExp))
      throw new Error(`${name} exclusion missing`);
    expect(project.testIgnore.test(file)).toBe(true);
  }
});

test("cross-host random lane uses a bounded scheduled workflow with issue filing", () => {
  const workflow = requireRecord(
    Bun.YAML.parse(
      readFileSync(".github/workflows/nightly-parity-e2e.yml", "utf8"),
    ),
  );
  expect(Object.keys(requireRecord(workflow["on"])).sort()).toEqual([
    "schedule",
    "workflow_dispatch",
  ]);
  const job = requireRecord(requireRecord(workflow["jobs"])["parity-e2e"]);
  const rawSteps = job["steps"];
  if (!Array.isArray(rawSteps)) throw new Error("Workflow steps unavailable");
  const steps = rawSteps.map(requireRecord);
  const random = steps.find((step) => step["id"] === "cross-host");
  if (!random) throw new Error("Random workflow step unavailable");
  expect(random["continue-on-error"]).toBe(true);
  expect(random["timeout-minutes"]).toBeLessThanOrEqual(12);
  expect(random["run"]).toContain("--project=parity-fuzzer");
  expect(random["run"]).toContain("--output=fuzz-playwright/cross-host");
  expect(random["run"]).toContain(
    "tee fuzz-artifacts/cross-host/cross-host.log",
  );
  expect(steps.some((step) => step["name"] === "Parity e2e specs")).toBe(false);
  const manual = requireRecord(
    Bun.YAML.parse(readFileSync(".github/workflows/parity-e2e.yml", "utf8")),
  );
  expect(Object.keys(requireRecord(manual["on"]))).toEqual([
    "workflow_dispatch",
  ]);
  const manualJob = requireRecord(requireRecord(manual["jobs"])["parity-e2e"]);
  const manualSteps = manualJob["steps"];
  if (!Array.isArray(manualSteps))
    throw new Error("Manual parity steps unavailable");
  const deterministic = manualSteps
    .map(requireRecord)
    .find((step) => step["name"] === "Parity e2e specs");
  expect(deterministic?.["run"]).toContain("--output=fuzz-playwright/parity");
  const parityUpload = manualSteps
    .map(requireRecord)
    .find(
      (step) =>
        typeof step["uses"] === "string" &&
        step["uses"].startsWith("actions/upload-artifact@"),
    );
  if (!parityUpload)
    throw new Error("Parity proof artifact upload unavailable");
  expect(parityUpload["if"]).toBe("always()");
  expect(requireRecord(parityUpload["with"])["path"]).toBe(
    "fuzz-playwright/parity",
  );
  const spec = readFileSync(resolve("tests/parity", file), "utf8");
  const recordsPath = spec.match(/writeFailureRecord\(\s*"([^"]+)"/)?.at(1);
  expect(recordsPath).toBe("fuzz-artifacts/cross-host/findings");
  const upload = steps.find(
    (step) => step["name"] === "Upload differential repro artifacts",
  );
  if (!upload) throw new Error("Repro artifact upload unavailable");
  expect(requireRecord(upload["with"])["path"]).toBe(
    "fuzz-artifacts/\nfuzz-playwright/\n",
  );
  const reporter = requireRecord(
    requireRecord(workflow["jobs"])["cross-host-report"],
  );
  expect(requireRecord(job["outputs"])["cross_host_outcome"]).toBe(
    "${{ steps.cross-host.outcome }}",
  );
  expect(reporter["if"]).toBe(
    "always() && github.ref == 'refs/heads/main' && (needs.parity-e2e.outputs.cross_host_outcome == 'failure' || (needs.parity-e2e.outputs.cross_host_outcome == 'success' && github.event_name == 'schedule'))",
  );
  expect(reporter["uses"]).toBe("./.github/workflows/fuzz-failure-report.yml");
  expect(reporter["with"]).toEqual({
    "artifact-pattern": "cross-host-differential-repro",
    "log-pattern": "**/fuzz-artifacts/cross-host/*.log",
    lane: "nightly-cross-host",
    result: "${{ needs.parity-e2e.outputs.cross_host_outcome }}",
  });
});

test("a dispatched run takes every cross-adapter spec and files its failures in its own lane", () => {
  const workflow = requireRecord(
    Bun.YAML.parse(
      readFileSync(".github/workflows/nightly-parity-e2e.yml", "utf8"),
    ),
  );
  const jobs = requireRecord(workflow["jobs"]);
  const job = requireRecord(jobs["parity-specs"]);
  expect(job["if"]).toBe("github.event_name == 'workflow_dispatch'");
  const rawSteps = job["steps"];
  if (!Array.isArray(rawSteps)) throw new Error("Parity steps unavailable");
  const steps = rawSteps.map(requireRecord);
  const specs = steps.find((step) => step["id"] === "parity");
  if (!specs) throw new Error("Parity spec step unavailable");
  expect(specs["continue-on-error"]).toBe(true);
  // The whole project: no spec file narrows it.
  expect(specs["run"]).toContain(
    "bunx playwright test --project=parity --workers=1 --output=fuzz-playwright/parity 2>&1 | tee fuzz-artifacts/parity/parity.log",
  );
  expect(requireRecord(job["outputs"])["parity_outcome"]).toBe(
    "${{ steps.parity.outcome }}",
  );
  const upload = steps.find(
    (step) =>
      typeof step["uses"] === "string" &&
      step["uses"].startsWith("actions/upload-artifact@"),
  );
  if (!upload) throw new Error("Parity report upload unavailable");
  expect(upload["if"]).toBe("always()");
  expect(requireRecord(upload["with"])["name"]).toBe("parity-spec-report");
  const reporter = requireRecord(jobs["parity-specs-report"]);
  expect(reporter["if"]).toBe(
    "always() && github.ref == 'refs/heads/main' && (needs.parity-specs.outputs.parity_outcome == 'failure' || (needs.parity-specs.outputs.parity_outcome == 'success' && github.event_name == 'schedule'))",
  );
  expect(reporter["uses"]).toBe("./.github/workflows/fuzz-failure-report.yml");
  expect(reporter["with"]).toEqual({
    "artifact-pattern": "parity-spec-report",
    "log-pattern": "**/fuzz-artifacts/parity/*.log",
    lane: "nightly-parity-specs",
    result: "${{ needs.parity-specs.outputs.parity_outcome }}",
  });
});
