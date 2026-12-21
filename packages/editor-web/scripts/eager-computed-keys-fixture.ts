// Fixture repositories for the eager computed-key check: each case writes a
// small `packages/app` tree and bundles it the way the eager check does.

import { build } from "esbuild";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { unreadComputedKeyLiterals } from "./eager-computed-keys";

/** Each case bundles its fixture; a loaded machine slows the bundler. */
export const BUILD_TIMEOUT = 60_000;

const roots: string[] = [];

export const removeFixtures = (): void => {
  for (const root of roots.splice(0))
    rmSync(root, { recursive: true, force: true });
};

type FixtureOptions = {
  /** Every module the bundle ships, whatever the fixture's own build says. */
  shipped?: ReadonlySet<string>;
  /** Writes a `package.json` declaring the fixture free of side effects. */
  sideEffectFree?: boolean;
};

type FixtureFindings = { unread: string[]; unsupported: string[] };

/** What the check finds when `entry.ts` imports from `files`. */
export const computedKeyFindings = async (
  files: Record<string, string>,
  { shipped, sideEffectFree = false }: FixtureOptions = {},
): Promise<FixtureFindings> => {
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
  return {
    unread: found.unread.map(
      ({ file, name }) => `${path.basename(file)} ${name}`,
    ),
    unsupported: found.unsupported.map(
      ({ file, line, shape }) => `${path.basename(file)}:${line} ${shape}`,
    ),
  };
};

/** The names of the unread literals when `entry.ts` imports from `files`. */
export const unread = async (
  files: Record<string, string>,
  options: FixtureOptions = {},
): Promise<string[]> => {
  const { unread: names, unsupported } = await computedKeyFindings(
    files,
    options,
  );
  if (unsupported.length > 0)
    throw new Error(`unsupported shapes: ${unsupported.join(", ")}`);
  return names;
};

export const MAP = `import { K } from "./k";
export const MAP = { [K.a]: "first", [K.b]: "second" } as const;
export const OTHER = 1;
`;

type Hop = "named" | "renamed" | "star" | "imported";
type Read = "value" | "type" | "none" | "lazy";

/** A chain of modules passing the map on to an entry at its end. */
export const chain = (
  hops: readonly Hop[],
  read: Read,
): Record<string, string> => {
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
