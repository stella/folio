// A top-level object or array literal with a computed key (`{ [K.a]: … }`)
// survives tree shaking: the bundler cannot prove reading the key is free of
// side effects, so the literal ships even when nothing reads it. To find the
// ones the eager graph never reads, the graph is bundled again with each such
// literal wrapped in a pure call that carries a marker: the bundler's own
// tree shaking then drops exactly the literals no eager code reads, through
// any import, re-export or scope, and never counts a read in type syntax.

import { build, type BuildOptions, type Plugin } from "esbuild";
import { realpathSync } from "node:fs";
import path from "node:path";

import {
  type Node,
  parseSourceModule,
  staticStringValue,
  walkAst,
} from "../../../scripts/lib/oxc-ast";

export type ComputedKeyLiteral = { file: string; name: string; line: number };

const MARKER_KEY = "__eagerComputedKeyLiteral";

const unwrapped = (node: Node): Node => {
  switch (node.type) {
    case "TSAsExpression":
    case "TSSatisfiesExpression":
    case "TSNonNullExpression":
    case "TSTypeAssertion":
    case "ParenthesizedExpression":
      return unwrapped(node.expression);
    default:
      return node;
  }
};

/** Whether evaluating the literal reads a computed key; function bodies run later. */
const evaluatesComputedKey = (literal: Node): boolean => {
  let found = false;
  walkAst(literal, (node) => {
    if (found) return false;
    if (
      node.type === "FunctionExpression" ||
      node.type === "ArrowFunctionExpression" ||
      node.type === "ClassExpression"
    )
      return false;
    if (
      node.type === "Property" &&
      node.computed &&
      staticStringValue(node.key) === undefined &&
      !(node.key.type === "Literal" && typeof node.key.value === "number")
    )
      found = true;
    return true;
  });
  return found;
};

type MarkedModule = {
  text: string;
  literals: (ComputedKeyLiteral & { marker: string })[];
};

export type MarkComputedKeyLiteralsOptions = {
  file: string;
  text: string;
  /** Names each literal uniquely across the build. */
  nextMarker: () => string;
};

/**
 * The module with each top-level computed-key literal wrapped in a pure call
 * whose result carries a marker.
 */
export const markComputedKeyLiterals = ({
  file,
  text,
  nextMarker,
}: MarkComputedKeyLiteralsOptions): MarkedModule => {
  const { program } = parseSourceModule(file, text);
  const edits: { at: number; insert: string }[] = [];
  const literals: MarkedModule["literals"] = [];
  const lineOf = (offset: number) => text.slice(0, offset).split("\n").length;
  const mark = (name: string, init: Node, line: number) => {
    const literal = unwrapped(init);
    if (
      (literal.type !== "ObjectExpression" &&
        literal.type !== "ArrayExpression") ||
      !evaluatesComputedKey(literal)
    )
      return;
    const marker = nextMarker();
    const entry =
      literal.type === "ObjectExpression"
        ? `${MARKER_KEY}: ${JSON.stringify(marker)},`
        : `${JSON.stringify(marker)},`;
    edits.push(
      { at: init.start, insert: "/* @__PURE__ */ (() => (" },
      { at: literal.start + 1, insert: entry },
      { at: init.end, insert: "))()" },
    );
    literals.push({ file, name, line, marker });
  };
  for (const statement of program.body) {
    const declaration =
      statement.type === "ExportNamedDeclaration"
        ? statement.declaration
        : statement;
    if (declaration?.type === "VariableDeclaration")
      for (const declarator of declaration.declarations)
        if (declarator.id.type === "Identifier" && declarator.init !== null)
          mark(declarator.id.name, declarator.init, lineOf(declarator.start));
    if (statement.type === "ExportDefaultDeclaration")
      mark("default", statement.declaration, lineOf(statement.start));
  }
  let marked = text;
  for (const { at, insert } of edits.toSorted((a, b) => b.at - a.at))
    marked = `${marked.slice(0, at)}${insert}${marked.slice(at)}`;
  return { text: marked, literals };
};

const LOADERS = {
  ".ts": "ts",
  ".mts": "ts",
  ".cts": "ts",
  ".tsx": "tsx",
  ".js": "js",
  ".mjs": "js",
  ".cjs": "js",
  ".jsx": "jsx",
} as const;
// Shipped inputs that hold no code.
const DATA_EXTENSIONS = new Set([".css", ".json"]);
const hasLoader = (extension: string): extension is keyof typeof LOADERS =>
  Object.hasOwn(LOADERS, extension);

export type UnreadComputedKeyLiteralsOptions = {
  /** The repository root; only modules under its `packages/` are checked. */
  root: string;
  /** The consumer build whose static graph is the eager one, without an output location. */
  consumer: BuildOptions;
  /**
   * The modules the consumer's eager bundle ships, as its metafile names
   * them. A module the bundle drops whole (an unused `sideEffects: false`
   * module) ships none of its literals.
   */
  shipped: ReadonlySet<string>;
};

/**
 * The computed-key literals the eager bundle ships that no eager code reads.
 * Dynamic imports stay outside the graph, so a read only from a lazily
 * loaded module does not count.
 */
export const unreadComputedKeyLiterals = async ({
  root: given,
  consumer,
  shipped,
}: UnreadComputedKeyLiteralsOptions): Promise<ComputedKeyLiteral[]> => {
  // The bundler names loaded files by their real path.
  const root = realpathSync(given);
  const packages = path.join(root, "packages") + path.sep;
  const literals: MarkedModule["literals"] = [];
  const loaded = new Set<string>();
  let count = 0;
  const nextMarker = () => {
    count += 1;
    return `folio-eager-computed-key-${count}`;
  };
  const marker: Plugin = {
    name: "eager-computed-keys",
    setup(bundle) {
      bundle.onResolve({ filter: /.*/ }, ({ kind, path: specifier }) =>
        kind === "dynamic-import" ? { path: specifier, external: true } : null,
      );
      bundle.onLoad(
        { filter: /\.(?:[cm]?tsx?|[cm]?jsx?)$/ },
        async ({ path: file }) => {
          const extension = path.extname(file);
          if (
            !file.startsWith(packages) ||
            file.includes(`${path.sep}node_modules${path.sep}`) ||
            !hasLoader(extension)
          )
            return null;
          const relative = path.relative(root, file).split(path.sep).join("/");
          const marked = markComputedKeyLiterals({
            file: relative,
            text: await Bun.file(file).text(),
            nextMarker,
          });
          loaded.add(relative);
          literals.push(...marked.literals);
          return { contents: marked.text, loader: LOADERS[extension] };
        },
      );
    },
  };
  const result = await build({
    ...consumer,
    absWorkingDir: root,
    bundle: true,
    splitting: false,
    minify: true,
    write: false,
    outfile: path.join(root, ".cache/eager-computed-keys/out.js"),
    // First, so no other plugin resolves a dynamic import into the graph.
    plugins: [marker, ...(consumer.plugins ?? [])],
  });
  // Fail closed: a shipped module the marker never saw could hold an unread
  // literal.
  for (const input of shipped)
    if (
      input.startsWith("packages/") &&
      !input.includes("/node_modules/") &&
      !DATA_EXTENSIONS.has(path.extname(input)) &&
      !loaded.has(input)
    )
      throw new Error(`${input} ships without its literals marked`);
  const output = result.outputFiles.map(({ text }) => text).join("\n");
  return literals
    .filter(
      ({ file, marker: id }) =>
        shipped.has(file) && !output.includes(JSON.stringify(id)),
    )
    .map(({ file, name, line }) => ({ file, name, line }));
};
