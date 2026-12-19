import { expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import process from "node:process";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";

test(
  "the report distinguishes virtual pages, unavailable timing and repeated save paths",
  () => {
    const directory = mkdtempSync(join(tmpdir(), "folio-measurements-"));
    try {
      for (const host of ["react", "vue"]) {
        const tasks =
          host === "react"
            ? { blockingMs: 0, longestTaskMs: 0 }
            : { blockingMs: null, longestTaskMs: null };
        const save = ["patch", "splice", "patch"].map((path) => ({
          path,
          ms: 8,
          bytes: 42,
        }));
        const row = {
          host,
          engine: "canonical",
          mode: "editing",
          runner: { cpu: "fixture", cores: 1 },
          document: { id: "sample", label: "Sample", bytes: 42 },
          open: [30, 20, 40].map((firstPageMs) => ({
            firstPageMs,
            laidOutMs: 50,
            pages: 100,
            pageElements: 3,
            ...tasks,
          })),
          typing: {
            keys: 1,
            frameMs: [15],
            layoutsPerKey: 1,
            measuredBlocksPerKey: 1,
          },
          save: {
            text: save,
            structural: save,
            textAfterStructural: save,
            full: save,
          },
          errors: [],
        };
        writeFileSync(join(directory, host + ".json"), JSON.stringify(row));
      }
      const result = expectExited(
        runChild([
          process.execPath,
          join(import.meta.dir, "engine-measurements-report.ts"),
          directory,
        ]),
      );
      expect(result.exitCode, result.stderr).toBe(0);
      const report = readFileSync(join(directory, "report.md"), "utf8");
      expect(report).toContain(
        "| Sample | 100 | 3 | 30 ms | 50 ms | 0 ms | 0 ms |",
      );
      expect(report).toContain(
        "| Sample | 100 | 3 | 30 ms | 50 ms | n/a | n/a |",
      );
      expect(report).toContain("8 ms (patch, splice, patch)");
    } finally {
      rmSync(directory, { recursive: true, force: true });
    }
  },
  subprocessTestTimeout(),
);
