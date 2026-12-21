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

const isDynamicKey = (key: Node): boolean =>
  staticStringValue(key) === undefined &&
  !(key.type === "Literal" && typeof key.value === "number");

/**
 * The eagerly evaluated shapes the scanner does not mark. A computed key in
 * one of them fails the check: the marker cannot tell whether it is read.
 */
export const UNSUPPORTED_SHAPES = {
  classMember:
    "a computed key in a class member, static initialiser, static block or decorator",
  invokedFunction:
    "a computed key inside an immediately invoked function or constructed class",
  awaitInLiteral: "`await` inside a computed-key literal",
  destructured: "a computed key in a destructuring declaration",
  otherExpression:
    "a computed key outside a top-level declaration's or default export's literal",
} as const;
type UnsupportedShapeKind = keyof typeof UNSUPPORTED_SHAPES;

type EagerEvent = {
  /** `argument`: a key of a literal a call receives as an argument; the call reads it. */
  kind: "key" | "argument" | UnsupportedShapeKind | "await";
  at: number;
};

const PURE_ANNOTATION = /\/\*\s*[#@]__PURE__\s*\*\/\s*$/u;

const isLiteral = (node: Node): boolean =>
  node.type === "ObjectExpression" || node.type === "ArrayExpression";

/** Whether `root` holds a dynamic computed key anywhere, deferred code included. */
const holdsComputedKey = (root: Node): boolean => {
  let found = false;
  walkAst(root, (node) => {
    if (found) return false;
    if (
      (node.type === "Property" ||
        node.type === "MethodDefinition" ||
        node.type === "PropertyDefinition" ||
        node.type === "AccessorProperty") &&
      node.computed &&
      isDynamicKey(node.key)
    )
      found = true;
    return true;
  });
  return found;
};

/**
 * What evaluating `root` while the module loads meets: computed keys, class
 * members and invoked functions that compute keys, and `await`. Function
 * bodies, methods and instance fields run later and are skipped. `text` is
 * the module source, read for pure-call annotations.
 */
const eagerEvents = (root: Node, text: string): EagerEvent[] => {
  const events: EagerEvent[] = [];
  const nested = (node: Node) => eagerEvents(node, text);
  const within = (
    node: Node,
    kind: "classMember" | "invokedFunction",
    awaits: "keep" | "drop",
  ) => {
    for (const event of nested(node))
      if (event.kind !== "await") events.push({ kind, at: event.at });
      else if (awaits === "keep") events.push(event);
  };
  const invoked = (callee: Node) => {
    if (
      callee.type !== "FunctionExpression" &&
      callee.type !== "ArrowFunctionExpression"
    )
      return false;
    const awaits = callee.async ? "drop" : "keep";
    for (const parameter of callee.params)
      within(parameter, "invokedFunction", awaits);
    if (callee.body !== null) within(callee.body, "invokedFunction", awaits);
    return true;
  };
  walkAst(root, (node) => {
    switch (node.type) {
      case "FunctionExpression":
      case "ArrowFunctionExpression":
      case "FunctionDeclaration":
        return false;
      case "TaggedTemplateExpression":
        if (!invoked(unwrapped(node.tag))) events.push(...nested(node.tag));
        events.push(...nested(node.quasi));
        return false;
      case "CallExpression":
      case "NewExpression": {
        const callee = unwrapped(node.callee);
        const constructsClass =
          node.type === "NewExpression" && callee.type === "ClassExpression";
        const isInvoked = !constructsClass && invoked(callee);
        if (constructsClass) {
          if (holdsComputedKey(callee))
            events.push({ kind: "invokedFunction", at: callee.start });
          events.push(...nested(callee).filter(({ kind }) => kind === "await"));
        } else if (!isInvoked) events.push(...nested(node.callee));
        // A call the bundler may drop when unused does not read its arguments.
        const reads =
          !isInvoked &&
          !constructsClass &&
          !PURE_ANNOTATION.test(
            text.slice(Math.max(0, node.start - 32), node.start),
          );
        for (const argument of node.arguments) {
          const argumentEvents = nested(argument);
          if (reads && isLiteral(unwrapped(argument)))
            for (const event of argumentEvents)
              events.push(
                event.kind === "key"
                  ? { kind: "argument", at: event.at }
                  : event,
              );
          else events.push(...argumentEvents);
        }
        return false;
      }
      case "ClassDeclaration":
      case "ClassExpression":
        for (const decorator of node.decorators)
          within(decorator, "classMember", "keep");
        for (const member of node.body.body) {
          if (member.type === "StaticBlock") {
            within(member, "classMember", "keep");
            continue;
          }
          if (
            (member.type !== "MethodDefinition" &&
              member.type !== "PropertyDefinition" &&
              member.type !== "AccessorProperty") ||
            (member.type === "PropertyDefinition" && member.declare)
          )
            continue;
          for (const decorator of member.decorators)
            within(decorator, "classMember", "keep");
          if (member.computed && isDynamicKey(member.key))
            events.push({ kind: "classMember", at: member.start });
          if (
            member.static &&
            member.value !== null &&
            member.type !== "MethodDefinition"
          )
            within(member.value, "classMember", "keep");
        }
        if (node.superClass !== null) events.push(...nested(node.superClass));
        return false;
      case "AwaitExpression":
        events.push({ kind: "await", at: node.start });
        return true;
      case "Property":
        if (node.computed && isDynamicKey(node.key))
          events.push({ kind: "key", at: node.start });
        return true;
      default:
        return true;
    }
  });
  return events;
};

/** A computed key the scanner meets in a shape it does not mark. */
export type UnsupportedShape = { file: string; line: number; shape: string };

type MarkedModule = {
  text: string;
  literals: (ComputedKeyLiteral & { marker: string })[];
  unsupported: UnsupportedShape[];
};

export type MarkComputedKeyLiteralsOptions = {
  file: string;
  text: string;
  /** Names each literal uniquely across the build. */
  nextMarker: () => string;
};

/** Statements that declare only types or ambient values evaluate nothing. */
const evaluatesNothing = (statement: Node): boolean =>
  statement.type === "TSTypeAliasDeclaration" ||
  statement.type === "TSInterfaceDeclaration" ||
  statement.type === "TSDeclareFunction" ||
  ("declare" in statement && statement.declare === true);

/**
 * The module with each top-level computed-key literal wrapped in a pure call
 * whose result carries a marker. The marked shapes, seen through type
 * assertions and parentheses:
 *
 * - `const`, `let` or `var` at the top level, exported or not, binding one
 *   name to an object or array literal;
 * - `export default` of an object or array literal.
 *
 * A key of a literal passed straight to a call that is not marked pure is
 * read by that call. Every other computed key evaluated while the module
 * loads is returned as unsupported rather than left unchecked.
 */
export const markComputedKeyLiterals = ({
  file,
  text,
  nextMarker,
}: MarkComputedKeyLiteralsOptions): MarkedModule => {
  const { program } = parseSourceModule(file, text);
  const edits: { at: number; insert: string }[] = [];
  const literals: MarkedModule["literals"] = [];
  const unsupported: UnsupportedShape[] = [];
  const lineOf = (offset: number) => text.slice(0, offset).split("\n").length;
  const reject = (kind: UnsupportedShapeKind, at: number) =>
    unsupported.push({
      file,
      line: lineOf(at),
      shape: UNSUPPORTED_SHAPES[kind],
    });
  const rejectEvents = (
    events: readonly EagerEvent[],
    keys: "otherExpression" | "destructured",
  ) => {
    for (const { kind, at } of events)
      if (kind !== "await" && kind !== "argument")
        reject(kind === "key" ? keys : kind, at);
  };
  const mark = (name: string, init: Node, line: number) => {
    const literal = unwrapped(init);
    const events = eagerEvents(init, text);
    if (!isLiteral(literal) || !events.some(({ kind }) => kind === "key")) {
      rejectEvents(events, "otherExpression");
      return;
    }
    const other = events.filter(
      ({ kind }) => kind !== "key" && kind !== "argument" && kind !== "await",
    );
    if (other.length > 0) {
      rejectEvents(other, "otherExpression");
      return;
    }
    const awaited = events.find(({ kind }) => kind === "await");
    if (awaited !== undefined) {
      reject("awaitInLiteral", awaited.at);
      return;
    }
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
    if (declaration === null || evaluatesNothing(declaration)) continue;
    if (declaration.type === "VariableDeclaration") {
      for (const declarator of declaration.declarations) {
        if (declarator.id.type === "Identifier") {
          if (declarator.init !== null)
            mark(declarator.id.name, declarator.init, lineOf(declarator.start));
          continue;
        }
        // Destructuring a marked literal keeps it whether or not a binding
        // is read, so the marker cannot tell.
        rejectEvents(eagerEvents(declarator, text), "destructured");
      }
    } else if (statement.type === "ExportDefaultDeclaration") {
      mark("default", statement.declaration, lineOf(statement.start));
    } else {
      rejectEvents(eagerEvents(declaration, text), "otherExpression");
    }
  }
  let marked = text;
  for (const { at, insert } of edits.toSorted((a, b) => b.at - a.at))
    marked = `${marked.slice(0, at)}${insert}${marked.slice(at)}`;
  return { text: marked, literals, unsupported };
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

export type ComputedKeyFindings = {
  unread: ComputedKeyLiteral[];
  unsupported: UnsupportedShape[];
};

/**
 * The computed-key literals the eager bundle ships that no eager code reads,
 * and the computed keys shipped modules evaluate in shapes the scanner does
 * not mark. Dynamic imports stay outside the graph, so a read only from a
 * lazily loaded module does not count.
 */
export const unreadComputedKeyLiterals = async ({
  root: given,
  consumer,
  shipped,
}: UnreadComputedKeyLiteralsOptions): Promise<ComputedKeyFindings> => {
  // The bundler names loaded files by their real path.
  const root = realpathSync(given);
  const packages = path.join(root, "packages") + path.sep;
  const literals: MarkedModule["literals"] = [];
  const unsupported: UnsupportedShape[] = [];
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
          unsupported.push(...marked.unsupported);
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
  return {
    unread: literals
      .filter(
        ({ file, marker: id }) =>
          shipped.has(file) && !output.includes(JSON.stringify(id)),
      )
      .map(({ file, name, line }) => ({ file, name, line })),
    unsupported: unsupported.filter(({ file }) => shipped.has(file)),
  };
};
