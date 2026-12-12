import { describe, expect, test } from "bun:test";

import {
  buildCargoMutantsArgs,
  diffPathsForPackages,
  normalizeSubprocessExitCode,
  parseRustMutantsArgs,
  RUST_MUTANT_PACKAGES,
} from "./rust-mutants";

describe("rust-mutants CLI argument parsing and command construction", () => {
  test("defaults to diff mode against origin/main across both Rust crates", () => {
    const parsed = parseRustMutantsArgs([]);
    expect(parsed).toEqual({
      baseRef: "origin/main",
      packages: RUST_MUTANT_PACKAGES,
      all: false,
      list: false,
    });
    expect(
      buildCargoMutantsArgs({
        options: parsed,
        diffFilePath: "/tmp/rust.diff",
      }),
    ).toEqual([
      "mutants",
      "--no-shuffle",
      "-p",
      "stella-docx-kernel",
      "-p",
      "stella-text-shaper",
      "--in-diff",
      "/tmp/rust.diff",
    ]);
  });

  test("supports full-crate mode, single package selection, list, jobs, and timeout", () => {
    const parsed = parseRustMutantsArgs([
      "--all",
      "--list",
      "-p",
      "stella-docx-kernel",
      "--jobs",
      "4",
      "--timeout",
      "120",
    ]);
    expect(parsed).toEqual({
      baseRef: "origin/main",
      packages: ["stella-docx-kernel"],
      all: true,
      list: true,
      jobs: 4,
      timeoutSeconds: 120,
    });
    expect(
      buildCargoMutantsArgs({
        options: parsed,
        diffFilePath: "/tmp/ignored.diff",
      }),
    ).toEqual([
      "mutants",
      "--no-shuffle",
      "-p",
      "stella-docx-kernel",
      "--list",
      "--jobs",
      "4",
      "--timeout",
      "120",
    ]);
  });

  test("rejects unknown packages and invalid numeric flags", () => {
    expect(() => parseRustMutantsArgs(["--package", "other-crate"])).toThrow();
    expect(() => parseRustMutantsArgs(["--jobs", "0"])).toThrow();
    expect(() => parseRustMutantsArgs(["--timeout", "abc"])).toThrow();
    expect(() => parseRustMutantsArgs(["--base"])).toThrow();
  });

  test("maps selected packages to their owning Rust source paths", () => {
    expect(diffPathsForPackages(["stella-docx-kernel"])).toEqual([
      "crates/docx-kernel/src",
    ]);
    expect(diffPathsForPackages(["stella-text-shaper"])).toEqual([
      "crates/text-shaper/src",
    ]);
  });

  test("normalizes signal-terminated subprocesses to non-zero exit code", () => {
    expect(normalizeSubprocessExitCode({ exitCode: 0, signalCode: null })).toBe(
      0,
    );
    expect(normalizeSubprocessExitCode({ exitCode: 2, signalCode: null })).toBe(
      2,
    );
    expect(
      normalizeSubprocessExitCode({ exitCode: null, signalCode: "SIGKILL" }),
    ).toBe(1);
  });
});
