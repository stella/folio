import { describe, expect, test } from "bun:test";

import {
  bundleRegions,
  createBlockTracker,
  type FunctionCoverage,
  type Region,
} from "../test/consumer-scenarios/support/branch-coverage";

const RESOLVE = [
  "const resolveAll = (items) => {",
  "\tif (items.length === 0) return [];",
  "\treturn items.map((item) => item.accepted ? item : null);",
  "};",
  "",
].join("\n");

/** A bundle in the `// path` marker form, `prefix` before everything. */
const markerBundle = (prefix: string): string =>
  [
    `${prefix}import { x } from "./other.js";`,
    "// src/ops/before.ts",
    "const before = () => 1;",
    "// src/ops/resolve.ts",
    RESOLVE,
    "// src/ops/after.ts",
    "const after = () => 2;",
    "",
  ].join("\n");

const regionBundle = [
  "//#region src/ops/apply.ts",
  "const applyOne = () => 3;",
  "//#endregion",
  "//#region src/ops/other.ts",
  "const other = () => 4;",
  "//#endregion",
  "",
].join("\n");

describe("bundleRegions", () => {
  test("slices a module from its marker to the next module's", () => {
    const source = markerBundle("");
    const [region, ...rest] = bundleRegions(source);
    expect(rest).toEqual([]);
    expect(region?.module).toBe("src/ops/resolve.ts");
    expect(source.slice(region?.start, region?.end)).toBe(`${RESOLVE}\n`);
  });

  test("slices a #region ... #endregion pair", () => {
    const regions = bundleRegions(regionBundle);
    expect(regions).toHaveLength(1);
    const [region] = regions;
    expect(region?.module).toBe("src/ops/apply.ts");
    expect(regionBundle.slice(region?.start, region?.end)).toBe(
      "const applyOne = () => 3;\n",
    );
  });

  test("a module that ends the bundle runs to its end", () => {
    const source = "// src/ops/apply.ts\nconst a = 1;";
    expect(bundleRegions(source)).toEqual([
      { module: "src/ops/apply.ts", start: 20, end: source.length },
    ]);
  });

  test("keeps only the modules asked for", () => {
    expect(bundleRegions(markerBundle(""), ["src/ops/after.ts"])).toHaveLength(
      1,
    );
    expect(bundleRegions(markerBundle(""), [])).toEqual([]);
  });
});

/** V8-shaped coverage of RESOLVE inside `source`. */
const coverageOf = (
  source: string,
  counts: { fn: number; empty: number; callback: number; accepted?: number },
): FunctionCoverage[] => {
  const at = (text: string): number => {
    const index = source.indexOf(text);
    if (index < 0) throw new Error(`missing ${text}`);
    return index;
  };
  const fnStart = at("(items) =>");
  const fnEnd = at("};\n") + 1;
  const emptyStart = at("return [];");
  const callbackStart = at("(item) =>");
  const callbackEnd = at(" : null)") + " : null".length;
  const acceptedStart = at("item : null");
  const ranges = [
    { startOffset: fnStart, endOffset: fnEnd, count: counts.fn },
    {
      startOffset: emptyStart,
      endOffset: emptyStart + "return [];".length,
      count: counts.empty,
    },
  ];
  const callback = [
    {
      startOffset: callbackStart,
      endOffset: callbackEnd,
      count: counts.callback,
    },
  ];
  if (counts.accepted !== undefined)
    callback.push({
      startOffset: acceptedStart,
      endOffset: acceptedStart + "item".length,
      count: counts.accepted,
    });
  return [
    {
      functionName: "",
      ranges: [{ startOffset: 0, endOffset: source.length, count: 0 }],
    },
    { functionName: "resolveAll", ranges },
    { functionName: "", ranges: callback },
  ];
};

const trackerFor = (source: string) => {
  const regions: Region[] = bundleRegions(source);
  return createBlockTracker((url) =>
    url === "file:///bundle.js" ? regions : [],
  );
};

describe("block keys", () => {
  test("name the nearest named function and offsets relative to it", () => {
    const source = markerBundle("");
    const keys = trackerFor(source).observe([
      {
        url: "file:///bundle.js",
        functions: coverageOf(source, {
          fn: 1,
          empty: 0,
          callback: 2,
          accepted: 1,
        }),
      },
    ]);
    expect(keys).toEqual([
      "block resolve.ts resolveAll+0:108",
      "block resolve.ts resolveAll+67:104",
      "block resolve.ts resolveAll+93:97",
    ]);
  });

  test("survive code added before the module", () => {
    const plain = markerBundle("");
    const shifted = markerBundle("const padding = 'ü→x'.repeat(40);\n");
    const counts = { fn: 1, empty: 1, callback: 1, accepted: 0 };
    const keysOf = (source: string): string[] =>
      trackerFor(source).observe([
        { url: "file:///bundle.js", functions: coverageOf(source, counts) },
      ]);
    expect(keysOf(shifted)).toEqual(keysOf(plain));
    expect(keysOf(plain)).toHaveLength(3);
  });

  test("a block left out because it ran as often as its parent still counts once known", () => {
    const source = markerBundle("");
    const tracker = trackerFor(source);
    const url = "file:///bundle.js";
    // First case: the accepted branch did not run, so V8 names it.
    const first = tracker.observe([
      {
        url,
        functions: coverageOf(source, {
          fn: 1,
          empty: 0,
          callback: 1,
          accepted: 0,
        }),
      },
    ]);
    expect(first).not.toContain("block resolve.ts resolveAll+93:97");
    // Second case: it ran every time its callback did, so V8 leaves it out.
    const second = tracker.observe([
      { url, functions: coverageOf(source, { fn: 1, empty: 0, callback: 3 }) },
    ]);
    expect(second).toContain("block resolve.ts resolveAll+93:97");
  });

  test("an uncalled function covers nothing, and scripts outside the regions are ignored", () => {
    const source = markerBundle("");
    const tracker = trackerFor(source);
    expect(
      tracker.observe([
        {
          url: "file:///bundle.js",
          functions: coverageOf(source, { fn: 0, empty: 0, callback: 0 }),
        },
        {
          url: "file:///elsewhere.js",
          functions: coverageOf(source, { fn: 1, empty: 1, callback: 1 }),
        },
      ]),
    ).toEqual([]);
  });
});
