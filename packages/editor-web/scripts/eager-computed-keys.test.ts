import { afterAll, expect, test } from "bun:test";

import { markComputedKeyLiterals } from "./eager-computed-keys";
import {
  BUILD_TIMEOUT,
  computedKeyFindings,
  MAP,
  removeFixtures,
  unread,
} from "./eager-computed-keys-fixture";

afterAll(removeFixtures);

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

const shapes = (text: string) =>
  markComputedKeyLiterals({ file: "map.ts", text, nextMarker: () => "m" });

test("computed keys in class members, static blocks and invoked functions are unsupported shapes", () => {
  const head = `import { K } from "./k";\n`;
  for (const [text, shape] of [
    [`${head}export const MAP = [class { [K.a]() {} }];\n`, "class member"],
    [`${head}class A { static [K.a] = 1; }\n`, "class member"],
    [`${head}class A { static { const m = { [K.a]: 1 }; } }\n`, "class member"],
    [
      `${head}export const MAP = (() => ({ [K.a]: 1 }))();\n`,
      "invoked function",
    ],
  ] as const) {
    const marked = shapes(text);
    expect(marked.literals).toEqual([]);
    expect(
      marked.unsupported.map(({ line, shape: kind }) => [
        line,
        kind.includes(shape),
      ]),
    ).toEqual([[2, true]]);
  }
});

test("keys a method body or a call argument holds are no unsupported shape", () => {
  const marked = shapes(
    `import { K } from "./k";\nclass A { m() { return { [K.a]: 1 }; } }\nexport const E = make({ [K.a]: 1 });\nregister({ [K.b]: 2 });\n`,
  );
  expect(marked).toEqual({
    text: expect.any(String),
    literals: [],
    unsupported: [],
  });
});

test("a destructuring declaration with computed keys is an unsupported shape", () => {
  for (const text of [
    `import { K } from "./k";\nexport const { a } = { [K.a]: 1 };\n`,
    `import { K } from "./k";\nexport const [a] = [{ [K.a]: 1 }];\n`,
    `import { K } from "./k";\nconst { b = { [K.b]: 1 } } = source;\n`,
  ]) {
    const marked = shapes(text);
    expect(marked.literals).toEqual([]);
    expect(marked.unsupported.map(({ line, shape }) => [line, shape])).toEqual([
      [2, "a computed key in a destructuring declaration"],
    ]);
  }
});

test("every other eagerly evaluated computed key is an unsupported shape", () => {
  const head = `import { K } from "./k";\n`;
  for (const text of [
    `${head}export const M = ((x = { [K.a]: 1 }) => x)();\n`,
    `${head}export const M = (() => ({ [K.a]: 1 }))\`\`;\n`,
    `${head}@tag({ [K.a]: 1 }) class A {}\n`,
    `${head}export const M = new (class { x = { [K.a]: 1 }; })();\n`,
    `${head}export = { [K.a]: 1 };\n`,
    `${head}namespace N { export const M = { [K.a]: 1 }; }\n`,
    `${head}export const M = /* @__PURE__ */ wrap({ [K.a]: 1 });\n`,
    `${head}export const M = (() => 0)({ [K.a]: 1 });\n`,
    `${head}export const M = new (class {})({ [K.a]: 1 });\n`,
    `${head}export const M = f(({ [K.a]: 1 }, 0));\n`,
    `${head}export const M = cond ? { [K.a]: 1 } : null;\n`,
  ]) {
    const marked = shapes(text);
    expect([text, marked.literals]).toEqual([text, []]);
    expect([text, marked.unsupported.map(({ line }) => line)]).toEqual([
      text,
      [2],
    ]);
  }
});

test("`await` inside an async invoked function is not top-level", () => {
  const marked = shapes(
    `import { K } from "./k";\nexport const MAP = { [K.a]: 1, p: (async () => await f())() };\n`,
  );
  expect(marked.unsupported).toEqual([]);
  expect(marked.literals.map(({ name }) => name)).toEqual(["MAP"]);
});

test("`await` in a constructed class inside a literal is an unsupported shape", () => {
  const marked = shapes(
    `import { K } from "./k";\nexport const M = { [K.a]: 1, x: new (class extends (await base()) {})() };\n`,
  );
  expect(marked.literals).toEqual([]);
  expect(marked.unsupported.map(({ line, shape }) => [line, shape])).toEqual([
    [2, "`await` inside a computed-key literal"],
  ]);
});

test("a typed declaration reports the bound name", () => {
  expect(
    shapes(
      `import { K } from "./k";\nexport const MAP: Record<string, number> = { [K.a]: 1 };\n`,
    ).literals.map(({ name }) => name),
  ).toEqual(["MAP"]);
});

test(
  "`await` inside a computed-key literal is an unsupported shape, not a build failure",
  async () => {
    expect(
      await computedKeyFindings({
        "map.ts": `export const MAP = { [await Promise.resolve("x")]: 1 };\nconsole.log(MAP);\n`,
        "entry.ts": `import "./map";\n`,
      }),
    ).toEqual({
      unread: [],
      unsupported: ["map.ts:1 `await` inside a computed-key literal"],
    });
  },
  BUILD_TIMEOUT,
);

test(
  "a literal the plain build already drops is still reported: nothing reads it",
  async () => {
    expect(
      await unread({
        "map.ts": `const K = "x";\nconst MAP = { [K]: 1 };\nconsole.log(1);\n`,
        "entry.ts": `import "./map";\n`,
      }),
    ).toEqual(["map.ts MAP"]);
  },
  BUILD_TIMEOUT,
);
