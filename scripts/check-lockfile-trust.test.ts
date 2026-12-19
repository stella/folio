import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";

import {
  LOCK_PROJECTS,
  restoreEmptyTrust,
  trustViolation,
} from "./check-lockfile-trust";

describe("lockfile trusted dependencies", () => {
  test("a lock that records the manifest's list passes", () => {
    expect(
      trustViolation(
        ".",
        { trustedDependencies: [] },
        { trustedDependencies: [] },
      ),
    ).toBeUndefined();
    expect(
      trustViolation(
        ".",
        { trustedDependencies: ["b", "a"] },
        { trustedDependencies: ["a", "b"] },
      ),
    ).toBeUndefined();
  });

  test("a lock that omits an empty list names the fix", () => {
    expect(trustViolation(".", { trustedDependencies: [] }, {})).toContain(
      "check-lockfile-trust.ts --write",
    );
  });

  test("an omitted empty list round-trips both committed lock formats exactly", () => {
    for (const project of LOCK_PROJECTS) {
      const expected = readFileSync(
        join(import.meta.dir, "..", project, "bun.lock"),
        "utf8",
      );
      const omitted = expected.replace(
        /^  "trustedDependencies": \[\],\r?\n/m,
        "",
      );
      expect(omitted).not.toBe(expected);
      const manifest = { trustedDependencies: [] };
      expect(restoreEmptyTrust(manifest, omitted)).toBe(expected);
      expect(restoreEmptyTrust(manifest, expected)).toBe(expected);
    }
  });

  test("a repair retains the lockfile's line endings", () => {
    const source = '{\r\n  "packages": {},\r\n}\r\n';
    expect(restoreEmptyTrust({ trustedDependencies: [] }, source)).toBe(
      '{\r\n  "trustedDependencies": [],\r\n  "packages": {},\r\n}\r\n',
    );
  });

  test("changes to an explicit policy require review", () => {
    for (const [manifest, lock] of [
      [{ trustedDependencies: ["example"] }, {}],
      [{ trustedDependencies: [] }, { trustedDependencies: ["example"] }],
      [{ trustedDependencies: [] }, { trustedDependencies: null }],
    ] as const) {
      const source = JSON.stringify(lock);
      expect(restoreEmptyTrust(manifest, source)).toBe(source);
      expect(trustViolation(".", manifest, lock)).toBeDefined();
    }
  });

  test("an unrecognized layout cannot be repaired", () => {
    expect(() =>
      restoreEmptyTrust({ trustedDependencies: [] }, '{"workspaces": {}}'),
    ).toThrow("lockfile format");
  });
});
