import { describe, expect, test } from "bun:test";

import { WIRE_DIRECTORY, wireCheckCounts } from "./lib/wire-check-count";
import {
  compareWireChecks,
  measure,
  measureCheckout,
  recordedCounts,
} from "./wire-check-baseline";
import baseline from "./wire-check-baseline.json";

const count = (text: string) => wireCheckCounts("wire.ts", text);

describe("unproven wire checks", () => {
  test("counts each boundedJson field, not its declaration, import or export", () => {
    expect(
      count(`
        import { boundedJson as unused } from "./a";
        export const boundedJson = () => true;
        export { boundedJson as alias };
        const table = { a: boundedJson, b: optional(boundedJson) };
      `).boundedJson,
    ).toBe(2);
  });

  test("counts tables typed with plain validators and table literals built without a type", () => {
    expect(
      count(`
        const a = object({ x: string } satisfies RecordFields<A>);
        const b = { x: string } satisfies Kinds<B>;
        const c = { x: string } satisfies OperationFields<"insertText">;
        const d = { x: string } satisfies Record<keyof D, Validator>;
        const e = object({ x: string });
        const f = properties({ x: string }, true);
        const g = kinded({ k: { type: string } });
      `).untypedTables,
    ).toBe(7);
  });

  test("a ModelFields table, or a record of non-validators, is not counted", () => {
    expect(
      count(`
        const a = { x: string } satisfies ModelFields<A>;
        const b = { x: true } as const satisfies Record<Kind, true>;
        const c = object(a);
      `),
    ).toEqual({ boundedJson: 0, untypedTables: 0 });
  });

  test("a table literal under a satisfies Check or ModelFields in the same expression is proven", () => {
    expect(
      count(`
        const level = oneOf(
          object({ kind: literal("bodyText") }),
          object({ kind: literal("heading"), level: number }),
        ) satisfies Check<OutlineLevel>;
        const image = object({
          size: object({ width: number }),
        } satisfies ModelFields<Image>);
      `).untypedTables,
    ).toBe(0);
  });

  test("a satisfies outside the function that builds the table proves nothing", () => {
    expect(
      count(`
        const check = ((value) => object({ x: string })(value)) satisfies Check<X>;
      `).untypedTables,
    ).toBe(1);
  });
});

describe("the ratchet", () => {
  const file = "packages/docx-core/src/ops/sequencing/wireRecords.ts";

  test("a rise fails and names the count", () => {
    expect(
      compareWireChecks({
        baseline: { [file]: { boundedJson: 3, untypedTables: 2 } },
        current: { [file]: { boundedJson: 4, untypedTables: 2 } },
        mergeBase: { [file]: { boundedJson: 3, untypedTables: 2 } },
      }),
    ).toEqual({
      raised: [`${file}: boundedJson fields 3 -> 4`],
      lowered: [],
    });
  });

  test("a fall must lower the baseline", () => {
    expect(
      compareWireChecks({
        baseline: { [file]: { boundedJson: 3, untypedTables: 2 } },
        current: { [file]: { boundedJson: 3, untypedTables: 1 } },
        mergeBase: { [file]: { boundedJson: 3, untypedTables: 2 } },
      }),
    ).toEqual({
      raised: [],
      lowered: [`${file}: tables not typed as ModelFields 2 -> 1`],
    });
  });

  test("a module missing from the baseline starts from zero", () => {
    expect(
      compareWireChecks({
        baseline: {},
        current: { [file]: { boundedJson: 1, untypedTables: 0 } },
        mergeBase: {},
      }).raised,
    ).toEqual([`${file}: boundedJson fields 0 -> 1`]);
  });
});

test("raising the recorded baseline cannot hide a rise over the merge base", () => {
  const file = "packages/docx-core/src/ops/sequencing/envelope.ts";
  const current = { [file]: { boundedJson: 3, untypedTables: 92 } };
  const mergeBase = { [file]: { boundedJson: 2, untypedTables: 93 } };
  expect(
    compareWireChecks({ baseline: current, current, mergeBase }).raised,
  ).toEqual([`${file}: boundedJson fields 2 -> 3`]);
});

test("the committed counts match every wire module", () => {
  expect(recordedCounts(measureCheckout())).toEqual(baseline);
});

test("follows local and imported aliases and counts each use", () => {
  expect(
    count(`
    import { boundedJson as json } from "./wireRecords";
    const anyValue = json;
    const table = { x: anyValue, y: optional(json), z: anyValue };
    object(table);
  `),
  ).toEqual({ boundedJson: 3, untypedTables: 1 });
  expect(
    count(`
    const anyValue = boundedJson;
    const fields = { x: anyValue, y: anyValue };
    const alias = fields;
    properties(alias, true);
  `),
  ).toEqual({ boundedJson: 2, untypedTables: 1 });
});

test("a missing module cannot silently remove a recorded count", () => {
  const prior = { "gone.ts": { boundedJson: 1, untypedTables: 0 } };
  expect(() =>
    compareWireChecks({ baseline: prior, current: {}, mergeBase: prior }),
  ).toThrow("gone.ts");
});

test("a sibling starts at zero and the two entry modules are required", () => {
  const sibling = WIRE_DIRECTORY + "/newFields.ts";
  const files = [...Object.keys(baseline), sibling];
  const read = (file: string) =>
    file === sibling ? "object({x: boundedJson})" : "";
  const current = measure(files, read);
  expect(current[sibling]).toEqual({ boundedJson: 1, untypedTables: 1 });
  expect(
    compareWireChecks({ baseline, mergeBase: baseline, current }).raised,
  ).toHaveLength(2);
  expect(() => measure([sibling], read)).toThrow("envelope.ts");
});

test("unresolved builder inputs count once per call", () => {
  expect(
    count(`
    import { imported } from "./fields";
    object(imported);
    properties(makeFields());
    object({...imported});
    kinded(branches.current);
  `).untypedTables,
  ).toBe(4);
});

test("wire helpers require named imports", () => {
  expect(() =>
    count('import * as checks from "./wireRecords"; checks.object({});'),
  ).toThrow("wireRecords");
});
