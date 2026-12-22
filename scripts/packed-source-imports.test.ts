import { expect, test } from "bun:test";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import { escapedSourceImports } from "./packed-source-imports";

test("installed source may reach the package root but not a sibling checkout", async () => {
  const root = await mkdtemp(path.join(tmpdir(), "packed-imports-"));
  try {
    await Bun.write(
      path.join(root, "src/view.ts"),
      'export * from "../../sibling";',
    );
    await Bun.write(
      path.join(root, "src/ui.tsx"),
      'import("./nested/../../../sibling");',
    );
    await Bun.write(
      path.join(root, "src/editor.css"),
      `
      @import url("../../core/editor.css");
      @import "@stll/folio-core/hidden-editor.css";
      /* @import "../../comment.css"; */
    `,
    );
    await Bun.write(
      path.join(root, "src/editor.vue"),
      `
      <script setup lang="ts">import type { T } from "../../other";</script>
      <style>@import "../../theme.css";</style>
      <template src="../template.html" />
    `,
    );
    expect(await escapedSourceImports(root)).toEqual([
      "src/editor.css -> ../../core/editor.css",
      "src/editor.vue -> ../../other",
      "src/editor.vue -> ../../theme.css",
      "src/ui.tsx -> ./nested/../../../sibling",
      "src/view.ts -> ../../sibling",
    ]);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});
