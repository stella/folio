/**
 * Compare median parse times for folio and the optional python-docx parser.
 * Both time the same fixtures in-process and build different document models.
 * Run on demand with `bun benchmarks/cross-language/run.ts`.
 */
import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { parseDocx as folioParse } from "@stll/folio-core/docx/parser";

const HERE = dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = resolve(HERE, "../..");
const ITERATIONS = 20;

type FixtureSize = "small" | "medium" | "large";

const FIXTURES: ReadonlyArray<{ size: FixtureSize; path: string }> = [
  { size: "small", path: "tests/visual/fixtures/docx-editor-demo.docx" },
  { size: "medium", path: "tests/visual/fixtures/sample.docx" },
  { size: "large", path: "tests/visual/fixtures/podily-bps.docx" },
];

function median(xs: number[]): number {
  const sorted = [...xs].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  if (sorted.length % 2 === 1) {
    return sorted[mid] ?? 0;
  }
  return ((sorted[mid - 1] ?? 0) + (sorted[mid] ?? 0)) / 2;
}

async function benchFolio(absPath: string): Promise<number> {
  const bytes = readFileSync(absPath);
  const samples: number[] = [];
  for (let i = 0; i < ITERATIONS; i += 1) {
    const copy = new Uint8Array(bytes);
    const start = performance.now();
    await folioParse(copy);
    samples.push(performance.now() - start);
  }
  return median(samples);
}

function benchPython(absPaths: string[]): Map<string, number> {
  const out = new Map<string, number>();
  const result = spawnSync(
    "python3",
    [resolve(HERE, "parse.py"), ...absPaths],
    {
      encoding: "utf-8",
    },
  );
  if (result.status !== 0) {
    const why = (result.stderr || result.error?.message || "")
      .slice(0, 120)
      .trim();
    console.warn(`  python-docx: skipped (${why})`);
    return out;
  }
  try {
    const parsed = JSON.parse(result.stdout) as Array<{
      path: string;
      median_ms: number;
    }>;
    for (const row of parsed) {
      out.set(resolve(row.path), row.median_ms);
    }
  } catch {
    console.warn(`  python-docx: skipped (unparseable output)`);
  }
  return out;
}

const absPaths = FIXTURES.map((fixture) => resolve(REPO_ROOT, fixture.path));
const python = benchPython(absPaths);

const fmt = (n: number | undefined): string =>
  n === undefined ? "—" : n.toFixed(2);

const rows: Array<Record<string, string>> = [];
for (const fixture of FIXTURES) {
  const abs = resolve(REPO_ROOT, fixture.path);
  rows.push({
    fixture: fixture.size,
    "folio · JS (ms)": fmt(await benchFolio(abs)),
    "python-docx (ms)": fmt(python.get(abs)),
  });
}

console.log(
  "\nparse · median ms per parse (lower is faster; outputs differ per library)\n",
);
console.table(rows);
