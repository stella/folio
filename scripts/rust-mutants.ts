#!/usr/bin/env bun
/**
 * Diff-scoped Rust mutation testing over `stella-docx-kernel` and
 * `stella-text-shaper` using `cargo-mutants --in-diff`.
 *
 * Defaults to mutating only Rust source lines changed relative to `origin/main`
 * (`--base <ref>`), exiting 0 immediately when no Rust `src/` lines changed.
 * Pass `--all` for a full-crate mutation run or `--list` to inspect mutants.
 */

import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

export const RUST_MUTANT_PACKAGES = [
  "stella-docx-kernel",
  "stella-text-shaper",
] as const;

export type RustMutantPackage = (typeof RUST_MUTANT_PACKAGES)[number];

export const RUST_MUTANT_PACKAGE_PATHS = {
  "stella-docx-kernel": "crates/docx-kernel/src",
  "stella-text-shaper": "crates/text-shaper/src",
} as const satisfies Record<RustMutantPackage, string>;

export const diffPathsForPackages = (
  packages: readonly RustMutantPackage[],
): string[] => packages.map((pkg) => RUST_MUTANT_PACKAGE_PATHS[pkg]);

export const normalizeSubprocessExitCode = ({
  exitCode,
  signalCode,
}: {
  exitCode: number | null;
  signalCode: string | number | null;
}): number => {
  if (exitCode !== null) return exitCode;
  if (signalCode !== null) {
    process.stderr.write(
      `Subprocess terminated by signal ${String(signalCode)}\n`,
    );
  }
  return 1;
};

export type RustMutantsOptions = {
  baseRef: string;
  packages: readonly RustMutantPackage[];
  all: boolean;
  list: boolean;
  jobs?: number;
  timeoutSeconds?: number;
};

const isRustMutantPackage = (value: string): value is RustMutantPackage =>
  RUST_MUTANT_PACKAGES.some((pkg) => pkg === value);

const parsePositiveInt = (flag: string, raw: string | undefined): number => {
  const parsed = Number(raw);
  if (!Number.isSafeInteger(parsed) || parsed <= 0) {
    throw new Error(`${flag} expects a positive integer, got ${String(raw)}`);
  }
  return parsed;
};

export const parseRustMutantsArgs = (
  argv: readonly string[],
): RustMutantsOptions => {
  let baseRef = "origin/main";
  const selectedPackages: RustMutantPackage[] = [];
  let all = false;
  let list = false;
  let jobs: number | undefined;
  let timeoutSeconds: number | undefined;

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv.at(i);
    if (arg === "--all") {
      all = true;
    } else if (arg === "--list") {
      list = true;
    } else if (arg === "--base") {
      const next = argv.at(++i);
      if (next === undefined || next.length === 0) {
        throw new Error("--base requires a git ref");
      }
      baseRef = next;
    } else if (arg === "--package" || arg === "-p") {
      const next = argv.at(++i);
      if (next === undefined || !isRustMutantPackage(next)) {
        throw new Error(
          `--package must be one of ${RUST_MUTANT_PACKAGES.join(", ")}, got ${String(next)}`,
        );
      }
      if (!selectedPackages.includes(next)) {
        selectedPackages.push(next);
      }
    } else if (arg === "--jobs" || arg === "-j") {
      jobs = parsePositiveInt(arg, argv.at(++i));
    } else if (arg === "--timeout") {
      timeoutSeconds = parsePositiveInt(arg, argv.at(++i));
    } else {
      throw new Error(`Unknown argument: ${String(arg)}`);
    }
  }

  return {
    baseRef,
    packages:
      selectedPackages.length > 0 ? selectedPackages : RUST_MUTANT_PACKAGES,
    all,
    list,
    ...(jobs === undefined ? {} : { jobs }),
    ...(timeoutSeconds === undefined ? {} : { timeoutSeconds }),
  };
};

export const buildCargoMutantsArgs = ({
  options,
  diffFilePath,
}: {
  options: RustMutantsOptions;
  diffFilePath?: string;
}): string[] => {
  const args = ["mutants", "--no-shuffle"];
  for (const pkg of options.packages) {
    args.push("-p", pkg);
  }
  if (!options.all && diffFilePath !== undefined) {
    args.push("--in-diff", diffFilePath);
  }
  if (options.list) {
    args.push("--list");
  }
  if (options.jobs !== undefined) {
    args.push("--jobs", String(options.jobs));
  }
  if (options.timeoutSeconds !== undefined) {
    args.push("--timeout", String(options.timeoutSeconds));
  }
  return args;
};

const run = (): number => {
  const options = parseRustMutantsArgs(process.argv.slice(2));
  const diffPaths = diffPathsForPackages(options.packages);

  let tempDir: string | undefined;
  let diffFilePath: string | undefined;
  try {
    if (!options.all) {
      const revProc = Bun.spawnSync(
        [
          "git",
          "rev-parse",
          "--verify",
          "--end-of-options",
          `${options.baseRef}^{commit}`,
        ],
        { stdout: "pipe", stderr: "pipe" },
      );
      const revExit = normalizeSubprocessExitCode(revProc);
      if (revExit !== 0) {
        process.stderr.write(
          `Invalid --base ref ${options.baseRef}:\n${revProc.stderr.toString()}\n`,
        );
        return revExit;
      }
      const baseSha = revProc.stdout.toString().trim();

      const mergeBaseProc = Bun.spawnSync(
        ["git", "merge-base", baseSha, "HEAD"],
        { stdout: "pipe", stderr: "pipe" },
      );
      const mergeBaseExit = normalizeSubprocessExitCode(mergeBaseProc);
      if (mergeBaseExit !== 0) {
        process.stderr.write(
          `git merge-base against ${baseSha} failed:\n${mergeBaseProc.stderr.toString()}\n`,
        );
        return mergeBaseExit;
      }
      const mergeBaseSha = mergeBaseProc.stdout.toString().trim();

      const diffProc = Bun.spawnSync(
        ["git", "diff", "--unified=0", mergeBaseSha, "--", ...diffPaths],
        { stdout: "pipe", stderr: "pipe" },
      );
      const diffExit = normalizeSubprocessExitCode(diffProc);
      if (diffExit !== 0) {
        process.stderr.write(
          `git diff against ${baseSha} failed:\n${diffProc.stderr.toString()}\n`,
        );
        return diffExit;
      }
      const diffText = diffProc.stdout.toString();
      if (diffText.trim().length === 0) {
        process.stdout.write(
          `No Rust source changes under ${diffPaths.join(", ")} vs ${options.baseRef}; skipping cargo-mutants.\n`,
        );
        return 0;
      }
      tempDir = mkdtempSync(path.join(tmpdir(), "folio-rust-mutants-"));
      diffFilePath = path.join(tempDir, "rust.diff");
      writeFileSync(diffFilePath, diffText, "utf8");
    }

    const cargoArgs = buildCargoMutantsArgs({
      options,
      ...(diffFilePath === undefined ? {} : { diffFilePath }),
    });
    const proc = Bun.spawnSync(["cargo", ...cargoArgs], {
      stdout: "inherit",
      stderr: "inherit",
    });
    return normalizeSubprocessExitCode(proc);
  } finally {
    if (tempDir !== undefined) {
      rmSync(tempDir, { recursive: true, force: true });
    }
  }
};

if (import.meta.main) {
  process.exit(run());
}
