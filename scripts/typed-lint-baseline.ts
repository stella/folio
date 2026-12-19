import { readFileSync, writeFileSync } from "node:fs";
import { z } from "zod";

import { lintDiagnostics } from "./lib/lint-baseline";
import { compareCounts, countDiagnostics } from "./test-typecheck-baseline";

const baseline = new URL("./typed-lint-baseline.json", import.meta.url);

// Stable across line moves and indentation changes. Identical findings on
// identical lines in one file share a key and are counted with multiplicity.
export const fingerprint = (rule: string, sourceLine: string) => {
  const hash = new Bun.CryptoHasher("sha256").update(sourceLine.trim());
  return `${rule} ${hash.digest("hex").slice(0, 16)}`;
};

const main = () => {
  const sources = new Map<string, string[]>();
  const diagnostics = lintDiagnostics("typed", [
    "--ignore-pattern",
    "**/*.test.*",
    "--ignore-pattern",
    "**/__tests__/**",
    "--ignore-pattern",
    "**/__fixtures__/**",
    "packages/*/src/**/*.{ts,tsx}",
  ]).map(({ filename: file, labels, code, message }) => {
    const line = labels.at(0)?.span.line;
    const lines = sources.get(file) ?? readFileSync(file, "utf8").split("\n");
    sources.set(file, lines);
    const source = line === undefined ? undefined : lines.at(line - 1);
    if (!line || source === undefined)
      throw new Error(`Missing source for ${file} ${code}: ${message}`);
    return { file, line, code: fingerprint(code, source), message };
  });
  const current = countDiagnostics(diagnostics);
  // Bun reports unresolved Vue single-file imports here. Their two projects
  // still run vue-tsc, which understands .vue and rejects missing modules.
  const previous = z
    .record(z.string(), z.record(z.string(), z.number().int().positive()))
    .parse(JSON.parse(readFileSync(baseline, "utf8")));
  const { added, fixed } = compareCounts(previous, current);
  if (added.length > 0) {
    for (const { file, code, line, message } of diagnostics) {
      if ((previous[file]?.[code] ?? 0) < (current[file]?.[code] ?? 0))
        console.error(`${file}:${line}: ${code} ${message}`);
    }
    console.error(`New typed lint findings in ${added.length} locations.`);
    return 1;
  }
  if (fixed.length > 0) {
    if (!process.argv.includes("--write-baseline")) {
      console.error(
        "Shrink the typed lint baseline with bun run lint:typed --write-baseline",
      );
      return 1;
    }
    writeFileSync(baseline, JSON.stringify(current, null, 2) + "\n");
  }
  console.log(`Typed lint checked ${diagnostics.length} existing findings.`);
  return 0;
};
if (import.meta.main) process.exitCode = main();
