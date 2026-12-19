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

test(
  "wildcard exports retain nested and type-only modules with stable ESM imports",
  async () => {
    const root = await mkdtemp(path.join(tmpdir(), "folio-mirror-"));
    try {
      await mkdir(path.join(root, "src/nested"), { recursive: true });
      await writeFile(
        path.join(root, "package.json"),
        JSON.stringify({
          type: "module",
          sideEffects: false,
          exports: { ".": "./src/index.ts", "./*": "./src/*.ts" },
        }),
      );
      await writeFile(
        path.join(root, "tsconfig.json"),
        JSON.stringify({ compilerOptions: { module: "Preserve", types: [] } }),
      );
      await writeFile(
        path.join(root, "src/index.ts"),
        `
      import { z } from "./z";
      import { a } from "./nested";
      export const result: [typeof z, typeof a] = [z, a];
    `,
      );
      await writeFile(path.join(root, "src/z.ts"), "export const z = 1;");
      await writeFile(
        path.join(root, "src/nested/index.ts"),
        "export const a = 2;",
      );
      await writeFile(
        path.join(root, "src/types.ts"),
        `
      /** Published operation outcome. */
      export type Outcome =
        /** The operation completed. */
        | { kind: "completed" }
        /** The operation was refused. */
        | { kind: "refused"; reason: string };
      `,
      );
      await writeFile(
        path.join(root, "src/a.test.ts"),
        "export const test = true;",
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
      expect((await readdir(dist, { recursive: true })).toSorted()).toEqual([
        "index.d.ts",
        "index.js",
        "nested",
        "nested/index.d.ts",
        "nested/index.js",
        "types.d.ts",
        "types.js",
        "z.d.ts",
        "z.js",
      ]);
      const declaration = await readFile(path.join(dist, "types.d.ts"), "utf8");
      expect(declaration).toContain("Published operation outcome.");
      expect(declaration).toContain("The operation completed.");
      expect(declaration).toContain("The operation was refused.");
      expect(declaration).toContain('kind: "refused"');
      for (const file of ["index.js", "index.d.ts"]) {
        const code = await readFile(path.join(dist, file), "utf8");
        expect(code).toMatch(/\.\/nested\/index\.js.*\.\/z\.js/su);
      }
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  },
  subprocessTestTimeout(),
);
