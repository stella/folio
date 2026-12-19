import { panic } from "better-result";
import { expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import {
  workflowFixturePath,
  workflowReference,
} from "./lib/reusable-workflow-permissions";

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const repoRoot = path.resolve(import.meta.dir, "..");

const loadWorkflow = (file: string) => {
  const workflow: unknown = Bun.YAML.parse(
    readFileSync(path.join(repoRoot, ".github/workflows", file), "utf8"),
  );
  if (
    !isRecord(workflow) ||
    !isRecord(workflow["on"]) ||
    !isRecord(workflow["jobs"])
  ) {
    return panic(`Invalid artifact workflow: ${file}`);
  }
  return { jobs: workflow["jobs"], on: workflow["on"] };
};

function* generationCommands(jobs: Record<string, unknown>) {
  for (const [id, job] of Object.entries(jobs)) {
    if (!isRecord(job) || !Array.isArray(job["steps"])) continue;
    for (const step of job["steps"]) {
      if (!isRecord(step) || typeof step["run"] !== "string") continue;
      if (!step["run"].includes("wasm:generate")) continue;
      yield { id, image: job["runs-on"], command: step["run"] };
    }
  }
}

test("the pinned release workflow builds Wasm with the repository Rust channel", () => {
  const toolchain: unknown = Bun.TOML.parse(
    readFileSync(path.join(repoRoot, "rust-toolchain.toml"), "utf8"),
  );
  if (!isRecord(toolchain) || !isRecord(toolchain["toolchain"])) {
    return panic("Expected a Rust toolchain");
  }
  const channel = toolchain["toolchain"]["channel"];
  if (typeof channel !== "string") return panic("Expected a Rust channel");

  const release = loadWorkflow("release-pr.yml").jobs["version"];
  if (!isRecord(release) || typeof release["uses"] !== "string") {
    return panic("Expected a reusable release workflow");
  }
  const reference = workflowReference(release["uses"]);
  if (!reference) return panic("Expected a pinned release workflow");
  const callee: unknown = Bun.YAML.parse(
    readFileSync(workflowFixturePath(repoRoot, reference), "utf8"),
  );
  if (!isRecord(callee) || !isRecord(callee["jobs"])) {
    return panic("Expected release workflow jobs");
  }
  const version = callee["jobs"]["version"];
  if (!isRecord(version) || !Array.isArray(version["steps"])) {
    return panic("Expected release versioning steps");
  }
  // RUSTUP_TOOLCHAIN overrides rust-toolchain.toml even on an identical runner.
  expect(version["env"]).toMatchObject({ RUSTUP_TOOLCHAIN: channel });
  const install = version["steps"].find(
    (step: unknown) =>
      isRecord(step) &&
      typeof step["uses"] === "string" &&
      step["uses"].startsWith("dtolnay/rust-toolchain@"),
  );
  expect(install).toMatchObject({ with: { toolchain: channel } });
});

test("release and verification jobs generate Wasm on the same pinned image", () => {
  const release = loadWorkflow("release-pr.yml").jobs["version"];
  if (!isRecord(release) || !isRecord(release["with"])) {
    return panic("Release job needs reusable workflow inputs");
  }
  const inputs = release["with"];
  expect(inputs["prepare-rust-wasm"]).toBe(true);
  const labels = inputs["runs-on"];
  if (typeof labels !== "string") {
    return panic("Release job must pass explicit runner labels");
  }
  const runners: unknown = JSON.parse(labels);
  for (const file of ["canonical-wasm.yml", "ci.yml"]) {
    const generators = [...generationCommands(loadWorkflow(file).jobs)];
    expect(generators.length, file).toBeGreaterThan(0);
    for (const { id, image } of generators) {
      if (typeof image !== "string") return panic(`Missing image for ${id}`);
      expect(image, id).toMatch(/^ubuntu-\d+\.\d+$/u);
      expect(runners, id).toEqual([image]);
    }
  }
});

test("canonical artifact triggers cover their package command owners", () => {
  const workflow = loadWorkflow("canonical-wasm.yml");
  const trigger = workflow.on["pull_request"];
  if (!isRecord(trigger) || !Array.isArray(trigger["paths"])) {
    return panic("Canonical artifact workflow needs PR path filters");
  }
  const paths = trigger["paths"];
  if (!paths.every((pattern: unknown) => typeof pattern === "string")) {
    return panic("Canonical artifact path filters must be strings");
  }
  const selected = new Set<string>();
  for (const { command } of generationCommands(workflow.jobs)) {
    const name = command.match(/bun --filter '([^']+)' wasm:generate/u)?.at(1);
    if (name !== undefined) selected.add(name);
  }
  expect(selected.size).toBeGreaterThan(0);
  const exercised = new Set<string>();
  for (const manifestPath of new Bun.Glob("packages/*/package.json").scanSync({
    cwd: repoRoot,
  })) {
    const manifest: unknown = JSON.parse(
      readFileSync(path.join(repoRoot, manifestPath), "utf8"),
    );
    if (!isRecord(manifest) || typeof manifest["name"] !== "string") {
      return panic("Invalid workspace manifest");
    }
    if (!selected.has(manifest["name"])) continue;
    if (
      !isRecord(manifest["scripts"]) ||
      typeof manifest["scripts"]["wasm:generate"] !== "string"
    ) {
      return panic("Selected package needs a WASM generation command");
    }
    const script = manifest["scripts"]["wasm:generate"]
      .match(/bun ([^\s]+\.ts)(?:\s|$)/u)
      ?.at(1);
    if (script === undefined)
      return panic("Selected WASM command needs a generator script");
    const generatorPath = path.normalize(
      path.join(path.dirname(manifestPath), script),
    );
    for (const input of [manifestPath, generatorPath]) {
      expect(
        paths.some((pattern) => new Bun.Glob(pattern).match(input)),
        input,
      ).toBe(true);
    }
    exercised.add(manifest["name"]);
  }
  expect(exercised).toEqual(selected);
});
