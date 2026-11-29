import { describe, expect, test } from "bun:test";

import {
  applyDigests,
  auditRegistry,
  parseRecordedDigests,
  PATHLESS_REMOVAL,
} from "./property-pin-digests";

const FILE = "packages/core/src/x.property.test.ts";
const line = (seed: number, path: string, digest: string) =>
  JSON.stringify({ key: `${FILE}::law`, seed, path, digest });

describe("recorded digests", () => {
  test("a pin that reached two different cases is left out", () => {
    const { digests, conflicts } = parseRecordedDigests(
      [
        line(1, "2:3", "0000000a"),
        line(1, "2:3", "0000000a"),
        line(4, "5", "0000000b"),
        line(4, "5", "0000000c"),
      ].join("\n"),
    );
    expect([...digests.values()]).toEqual(["0000000a"]);
    expect(conflicts).toHaveLength(1);
  });

  test("a malformed line is refused", () => {
    expect(() => parseRecordedDigests('{"key":"k"}')).toThrow(
      "Invalid recorded digest line",
    );
  });
});

describe("applying digests", () => {
  const titles = {
    law: [
      { seed: 1, path: "2:3", note: "a", date: "2026-11-01" },
      { seed: 7, note: "b", date: "2026-11-02" },
      { seed: 9, path: "1", note: "c", date: "2026-11-03" },
    ],
  };

  test("pins with a recorded case get its digest; pathless pins get a removal note", () => {
    const { digests } = parseRecordedDigests(line(1, "2:3", "0000000a"));
    const { titles: next, changed } = applyDigests(FILE, titles, digests);
    expect(changed).toBe(2);
    expect(next["law"]).toEqual([
      {
        seed: 1,
        path: "2:3",
        digest: "0000000a",
        note: "a",
        date: "2026-11-01",
      },
      { seed: 7, removal: PATHLESS_REMOVAL, note: "b", date: "2026-11-02" },
      { seed: 9, path: "1", note: "c", date: "2026-11-03" },
    ]);
    // Applying again changes nothing.
    expect(applyDigests(FILE, next, digests).changed).toBe(0);
  });

  test("the audit lists pins with a path but no digest and pathless pins without a note", () => {
    const audit = auditRegistry({ [FILE]: titles });
    expect(audit).toMatchObject({ pins: 3, digested: 0, pathless: 1 });
    expect(audit.undigested).toHaveLength(2);
    expect(audit.pathlessWithoutRemoval).toEqual([`${FILE}::law seed 7`]);
  });
});
