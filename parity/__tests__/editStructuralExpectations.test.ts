import { Glob } from "bun";
import { describe, expect, test } from "bun:test";
import { createHash } from "node:crypto";
import path from "node:path";

import { EDIT_OPERATION_SCRIPTS } from "../fixtures/edit-operation-scripts";
import { readEditStructure } from "../fixtures/edit-structure";
import { runEditOperationScript } from "../fixtures/run-edit-operation-script";

const FIXTURES_DIR = path.join(import.meta.dir, "../fixtures");
const expectationFiles = [
  ...new Glob("*.expectation.json").scanSync({ cwd: FIXTURES_DIR }),
].sort();
const pinnedScripts = EDIT_OPERATION_SCRIPTS.filter(
  ({ expectation }) => expectation === "pinned",
);

/** Reviewed expectations the saved result does not match yet, with the reason. */
const KNOWN_DIFFERENCES: Readonly<Record<string, string>> = {
  "delete-row-next-to-merge":
    "the saved result keeps the merged cell's text in the surviving row",
};

const readExpectation = (id: string) =>
  Bun.file(path.join(FIXTURES_DIR, `${id}.expectation.json`)).json();

describe("saved edit structural expectations", () => {
  test("every pinned script has exactly one reviewed expectation", () => {
    expect(pinnedScripts.length).toBeGreaterThan(0);
    expect(expectationFiles).toEqual(
      pinnedScripts.map(({ id }) => `${id}.expectation.json`).toSorted(),
    );
    const unpinned = Object.keys(KNOWN_DIFFERENCES).filter(
      (id) => !pinnedScripts.some((script) => script.id === id),
    );
    expect(unpinned).toEqual([]);
  });

  // Outside the known-difference tests, so a stale seed never passes as one.
  test("every reviewed expectation names its script and current seed", async () => {
    for (const script of pinnedScripts) {
      const fixture = await readExpectation(script.id);
      expect(fixture.script).toBe(script.id);
      const seed = await Bun.file(
        path.join(FIXTURES_DIR, script.seed),
      ).arrayBuffer();
      expect([
        script.id,
        createHash("sha256").update(new Uint8Array(seed)).digest("hex"),
      ]).toEqual([script.id, fixture.seedSha256]);
    }
  });

  for (const script of pinnedScripts) {
    const known = KNOWN_DIFFERENCES[script.id];
    const run = known === undefined ? test : test.failing;
    run(
      `${script.id} matches its reviewed expectation${known === undefined ? "" : ` (known difference: ${known})`}`,
      async () => {
        const fixture = await readExpectation(script.id);
        const seed = await Bun.file(
          path.join(FIXTURES_DIR, script.seed),
        ).arrayBuffer();
        const saved = await runEditOperationScript(seed, script);
        expect(await readEditStructure(saved)).toEqual(fixture.structure);
      },
    );
  }
});
