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
export const lintBaselineCounts = (
  profile: keyof typeof baselineRules,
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
    const { diagnostics } = z
      .object({
        diagnostics: z.array(
          z.object({ code: z.string(), filename: z.string() }),
        ),
      })
      .parse(JSON.parse(readFileSync(report, "utf8")));
    const marker = baselineRules[profile].replace("/", "(") + ")";
    const counts = new Map<string, number>();
    for (const { code, filename } of diagnostics) {
      if (code !== marker) continue;
      const file = path
        .relative(root, path.resolve(root, filename))
        .replaceAll("\\", "/");
      counts.set(file, (counts.get(file) ?? 0) + 1);
    }
    return Object.fromEntries(
      [...counts.entries()].toSorted(([a], [b]) => a.localeCompare(b)),
    );
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
};
