import { expect, test } from "bun:test";
import {
  mkdir,
  mkdtemp,
  readdir,
  readFile,
  rm,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";

test(
  "published declarations retain transitive type edges and omit implementation modules",
  async () => {
    const root = await mkdtemp(path.join(tmpdir(), "folio-esm-"));
    try {
      await mkdir(path.join(root, "src"));
      await writeFile(
        path.join(root, "package.json"),
        JSON.stringify({ type: "module", exports: { ".": "./src/index.ts" } }),
      );
      await writeFile(
        path.join(root, "tsconfig.json"),
        JSON.stringify({ compilerOptions: { module: "Preserve", types: [] } }),
      );
      await writeFile(
        path.join(root, "src/index.ts"),
        `
      import { value } from "./private";
      export const result: number = value;
      export type { Outcome } from "./public";
    `,
      );
      await writeFile(
        path.join(root, "src/private.ts"),
        "export const value = 42;",
      );
      await writeFile(
        path.join(root, "src/public.ts"),
        `
      /** Published outcome. */
      export type Outcome = import("./detail").Detail;
    `,
      );
      await writeFile(
        path.join(root, "src/detail.ts"),
        "export type Detail = { ok: true };",
      );
      const result = expectExited(
        runChild(
          [
            process.execPath,
            path.join(import.meta.dir, "build-esm.ts"),
            "browser",
          ],
          { cwd: root },
        ),
      );
      expect(result.exitCode, result.stderr).toBe(0);
      const dist = path.join(root, "dist");
      expect((await readdir(dist)).toSorted()).toEqual([
        "detail.d.ts",
        "index.d.ts",
        "index.js",
        "public.d.ts",
      ]);
      expect(await readFile(path.join(dist, "public.d.ts"), "utf8")).toContain(
        "Published outcome.",
      );
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  },
  subprocessTestTimeout(),
);
