import { afterAll, expect, test } from "bun:test";
import { build } from "esbuild";
import fc from "fast-check";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../test/property-testing";
import {
  markComputedKeyLiterals,
  unreadComputedKeyLiterals,
} from "./eager-computed-keys";

// Each case bundles its fixture; a loaded machine slows the bundler.
const BUILD_TIMEOUT = 60_000;

const roots: string[] = [];
afterAll(() => {
  for (const root of roots) rmSync(root, { recursive: true, force: true });
});

type UnreadOptions = {
  /** Every module the bundle ships, whatever the fixture's own build says. */
  shipped?: ReadonlySet<string>;
  /** Writes a `package.json` declaring the fixture free of side effects. */
  sideEffectFree?: boolean;
};

/** The names of the unread literals when `entry.ts` imports from `files`. */
const unread = async (
  files: Record<string, string>,
  { shipped, sideEffectFree = false }: UnreadOptions = {},
): Promise<string[]> => {
  const root = mkdtempSync(path.join(tmpdir(), "eager-computed-keys-"));
  roots.push(root);
  const app = path.join(root, "packages", "app");
  mkdirSync(app, { recursive: true });
  writeFileSync(
    path.join(app, "k.ts"),
    `export const K = { a: "a", b: "b" } as const;\n`,
  );
  if (sideEffectFree)
    writeFileSync(
      path.join(app, "package.json"),
      JSON.stringify({ name: "app", sideEffects: false }),
    );
  for (const [name, text] of Object.entries(files))
    writeFileSync(path.join(app, name), text);
  const consumer = {
    stdin: { contents: `import "./packages/app/entry";`, resolveDir: root },
    format: "esm",
    platform: "browser",
  } as const;
  // The eager bundle as the size check builds it, with lazy modules left out.
  const eager = await build({
    ...consumer,
    absWorkingDir: root,
    bundle: true,
    write: false,
    metafile: true,
    outfile: path.join(root, "out.js"),
    plugins: [
      {
        name: "lazy",
        setup(bundle) {
          bundle.onResolve({ filter: /.*/ }, ({ kind, path: specifier }) =>
            kind === "dynamic-import"
              ? { path: specifier, external: true }
              : null,
          );
        },
      },
    ],
  });
  const found = await unreadComputedKeyLiterals({
    root,
    consumer,
    shipped:
      shipped ??
      new Set(
        Object.values(eager.metafile.outputs).flatMap(({ inputs }) =>
          Object.entries(inputs)
            .filter(([, input]) => input.bytesInOutput > 0)
            .map(([source]) => source),
        ),
      ),
  });
  return found.map(({ file, name }) => `${path.basename(file)} ${name}`);
};

const MAP = `import { K } from "./k";
export const MAP = { [K.a]: "first", [K.b]: "second" } as const;
export const OTHER = 1;
`;

test(
  "an exported computed-key literal nothing reads is reported",
  async () => {
    expect(
      await unread({ "map.ts": MAP, "entry.ts": `import "./map";\n` }),
    ).toEqual(["map.ts MAP"]);
  },
  BUILD_TIMEOUT,
);

test(
  "a runtime read through any import or re-export counts",
  async () => {
    const reads = [
      `import { MAP } from "./map";\nconsole.log(MAP);\n`,
      `import * as maps from "./map";\nconsole.log(maps);\n`,
      `import { MAP as renamed } from "./map";\nconsole.log(renamed[0]);\n`,
      `import { MAP } from "./barrel";\nconsole.log(MAP);\n`,
      `import { ns } from "./barrel";\nconsole.log(ns.MAP);\n`,
      `import value from "./default";\nconsole.log(value);\n`,
    ];
    for (const entry of reads)
      expect(
        await unread({
          "map.ts": MAP,
          "barrel.ts": `export { type K } from "./k";\nexport * from "./map";\nexport * as ns from "./map";\n`,
          "default.ts": `import { MAP } from "./map";\nexport default MAP;\n`,
          "entry.ts": entry,
        }),
      ).toEqual([]);
  },
  BUILD_TIMEOUT,
);

test(
  "a read in type syntax, a shadowing name or a sibling export is no reader",
  async () => {
    const reads = [
      `import type { MAP } from "./map";\nimport "./map";\nexport type Keys = keyof typeof MAP;\n`,
      `import { MAP, OTHER } from "./map";\nexport const x: typeof MAP | null = null;\nconsole.log(x, OTHER);\n`,
      `import { OTHER } from "./map";\nconsole.log(OTHER);\n`,
      `import "./map";\nconst f = (MAP: number) => MAP;\nconsole.log(f(1));\n`,
    ];
    for (const entry of reads)
      expect(await unread({ "map.ts": MAP, "entry.ts": entry })).toEqual([
        "map.ts MAP",
      ]);
  },
  BUILD_TIMEOUT,
);

test(
  "a read only from a lazily loaded module does not count",
  async () => {
    expect(
      await unread({
        "map.ts": MAP,
        "lazy.ts": `import { MAP } from "./map";\nexport const pick = () => MAP;\n`,
        "entry.ts": `import "./map";\nconsole.log(import("./lazy"));\n`,
      }),
    ).toEqual(["map.ts MAP"]);
  },
  BUILD_TIMEOUT,
);

test(
  "an unexported literal only dead code reads is reported, and one holding keys in functions is not one",
  async () => {
    expect(
      await unread({
        "map.ts": `import { K } from "./k";\nconst LOCAL = [{ [K.a]: 1 }];\nconst unused = () => LOCAL;\nexport const LATER = { make: () => ({ [K.a]: 1 }) };\nconsole.log(LATER);\n`,
        "entry.ts": `import "./map";\n`,
      }),
    ).toEqual(["map.ts LOCAL"]);
  },
  BUILD_TIMEOUT,
);

test("marking keeps the literal's value and names each literal once", () => {
  let count = 0;
  const marked = markComputedKeyLiterals({
    file: "map.ts",
    text: `${MAP}export default [{ [K.b]: 2 }];\n`,
    nextMarker: () => `m${(count += 1)}`,
  });
  expect(
    marked.literals.map(({ name, line, marker }) => [name, line, marker]),
  ).toEqual([
    ["MAP", 2, "m1"],
    ["default", 4, "m2"],
  ]);
  expect(marked.text).toContain(
    `export const MAP = /* @__PURE__ */ (() => ({__eagerComputedKeyLiteral: "m1", [K.a]: "first", [K.b]: "second" } as const))();`,
  );
});

test(
  "a module the bundle drops whole ships no literal to report",
  async () => {
    const files = {
      "map.ts": MAP,
      "barrel.ts": `export * from "./map";\nexport const USED = 1;\n`,
      "entry.ts": `import { USED } from "./barrel";\nconsole.log(USED);\n`,
    };
    expect(await unread(files, { sideEffectFree: true })).toEqual([]);
    expect(await unread(files)).toEqual(["map.ts MAP"]);
  },
  BUILD_TIMEOUT,
);

test(
  "a shipped module the marker did not load fails the check",
  async () => {
    await expect(
      unread(
        { "map.ts": MAP, "entry.ts": `import "./map";\n` },
        { shipped: new Set(["packages/app/elsewhere.ts"]) },
      ),
    ).rejects.toThrow(
      "packages/app/elsewhere.ts ships without its literals marked",
    );
  },
  BUILD_TIMEOUT,
);

type Hop = "named" | "renamed" | "star" | "imported";
type Read = "value" | "type" | "none" | "lazy";

/** A chain of modules passing the map on to an entry at its end. */
const chain = (hops: readonly Hop[], read: Read): Record<string, string> => {
  const files: Record<string, string> = { "map.ts": MAP };
  let exported = "MAP";
  hops.forEach((hop, index) => {
    const from = index === 0 ? "./map" : `./hop${index - 1}`;
    const next =
      hop === "renamed" || hop === "imported" ? `M${index}` : exported;
    files[`hop${index}.ts`] = {
      named: `export { ${exported} } from "${from}";\n`,
      renamed: `export { ${exported} as ${next} } from "${from}";\n`,
      star: `export * from "${from}";\n`,
      imported: `import { ${exported} } from "${from}";\nexport const ${next} = ${exported};\n`,
    }[hop];
    exported = next;
  });
  const last = hops.length === 0 ? "./map" : `./hop${hops.length - 1}`;
  files["lazy.ts"] =
    `import { ${exported} } from "${last}";\nexport const pick = () => ${exported};\n`;
  files["entry.ts"] = {
    value: `import { ${exported} } from "${last}";\nconsole.log(${exported});\n`,
    type: `import type { ${exported} } from "${last}";\nimport "${last}";\nexport type T = typeof ${exported};\n`,
    none: `import "${last}";\n`,
    lazy: `import "${last}";\nconsole.log(import("./lazy"));\n`,
  }[read];
  return files;
};

test(
  "a literal is reported exactly when no eager runtime read reaches it",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.array(fc.constantFrom("named", "renamed", "star", "imported"), {
          maxLength: 4,
        }),
        fc.constantFrom("value", "type", "none", "lazy"),
        async (hops, read) => {
          expect(await unread(chain(hops, read))).toEqual(
            read === "value" ? [] : ["map.ts MAP"],
          );
        },
      ),
      { numRuns: 40, id: "eager computed-key literal reads" },
    );
  },
  propertyTestTimeout(60_000),
);
