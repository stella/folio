import path from "node:path";

import { expectExited, runChild } from "./subprocess";

export const runLintFixtures = (...args: string[]) =>
  expectExited(
    runChild(
      [
        "bun",
        "lint",
        "--no-script",
        "-c",
        "oxlint.config.ts",
        "--no-ignore",
        "--format",
        "json",
        ...args,
      ],
      {
        cwd: path.resolve(import.meta.dir, ".."),
        env: { ...process.env, FOLIO_LINT_PROFILE: "fixtures" },
      },
    ),
  );
