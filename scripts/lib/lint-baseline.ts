import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { z } from "zod";

export const baselineRules = {
  "identity-attributes":
    "folio-identity-attributes/no-prefix-resolved-identity-read",
  "reserved-values": "folio-reserved-values/no-bare-reserved-compare",
} as const;

// Diagnostics exceed pipe capacity on a full package scan. Read Bun's JSON
// file and reject a different report shape before writing a smaller baseline.
export const lintDiagnostics = (
  profile: keyof typeof baselineRules | "typed",
  targets: readonly string[],
) => {
  const root = path.resolve(import.meta.dir, "../..");
  const directory = mkdtempSync(path.join(tmpdir(), `folio-${profile}-`));
  const report = path.join(directory, "report.json");
  try {
    const result = Bun.spawnSync(
      [
        process.execPath,
        "lint",
        "--no-script",
        ...(profile === "typed" ? ["--type-aware", "--type-check"] : []),
        "-c",
        "oxlint.config.ts",
        "--format",
        "json",
        "--output-file",
        report,
        ...targets,
      ],
      {
        cwd: root,
        env: { ...process.env, FOLIO_LINT_PROFILE: profile },
        stderr: "pipe",
      },
    );
    if (result.exitCode !== 0 && result.exitCode !== 1)
      throw new Error(`bun lint failed: ${result.stderr.toString()}`);
    const { diagnostics, number_of_files: files } = z
      .object({
        number_of_files: z.number().int().nonnegative(),
        diagnostics: z.array(
          z.object({
            code: z.string().min(1),
            filename: z.string().min(1),
            message: z.string(),
            labels: z.array(
              z.object({
                span: z.object({ line: z.number().int().positive() }),
              }),
            ),
          }),
        ),
      })
      .parse(JSON.parse(readFileSync(report, "utf8")));
    if (profile === "typed" && files === 0)
      throw new Error("Bun did not lint any package sources");
    if (result.exitCode !== 0 && diagnostics.length === 0)
      throw new Error(
        `Bun lint exited without diagnostics: ${result.stderr.toString()}`,
      );
    return diagnostics;
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
};

export const lintBaselineCounts = (
  profile: keyof typeof baselineRules,
  targets: readonly string[],
) => {
  const root = path.resolve(import.meta.dir, "../..");
  const marker = baselineRules[profile].replace("/", "(") + ")";
  const counts = new Map<string, number>();
  for (const { code, filename } of lintDiagnostics(profile, targets)) {
    if (code !== marker) continue;
    const file = path
      .relative(root, path.resolve(root, filename))
      .replaceAll("\\", "/");
    counts.set(file, (counts.get(file) ?? 0) + 1);
  }
  return Object.fromEntries(
    [...counts.entries()].toSorted(([a], [b]) => a.localeCompare(b)),
  );
};
