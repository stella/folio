// Revision records, comments, bookmarks and the other annotations of a
// package share one `w:id` space, and that space belongs to the document. Its
// owners are the editing session and docx-core's `sharedSpaceIds`, which
// derive every id from the document they serve. A process-wide counter holds
// ids for every document a process opens: one document's ids then depend on
// what the process opened before, and the counter's view of a document goes
// stale the moment another owner issues an id in it.
//
// Flagged:
//   import { mintRevisionId } from "../plugins/revisionIds";
//   import { mintBookmarkId } from "../../docx/bookmarkIds";
//   let allocator = createNumericIdAllocator({ space: "bookmark" });
//   (module scope, or assigned to a module-scope binding)
//
// Not flagged:
//   const ids = createNumericIdAllocator({ space: "bookmark" }); (in a function)
//   import { maxAnnotationIdInDoc } from "../plugins/revisionIds";
import path from "node:path";

import baseline from "./folio-shared-id-space.baseline.json" with { type: "json" };

type AstNode = Record<string, unknown> & { type: string };
type RuleContext = {
  filename: string;
  report: (descriptor: {
    node: unknown;
    messageId: "processMint" | "processAllocator" | "staleBaseline";
  }) => void;
};

const isNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof value.type === "string";

/** The process-wide mints and seeds, by the module that holds them. */
const PROCESS_MINTS: readonly (readonly [RegExp, ReadonlySet<string>])[] = [
  [
    /packages\/core\/src\/prosemirror\/plugins\/revisionIds(?:\.ts)?$/u,
    new Set([
      "mintRevisionId",
      "nextRevisionId",
      "nextRevisionIdRange",
      "claimRevisionIds",
      "reserveRevisionIds",
      "seedRevisionIdsAbove",
      "seedRevisionIdsFromDoc",
    ]),
  ],
  [
    /packages\/core\/src\/docx\/bookmarkIds(?:\.ts)?$/u,
    new Set([
      "reserveBookmarkIds",
      "mintBookmarkId",
      "reserveProseBookmarkIds",
    ]),
  ],
];
const ALLOCATOR_FACTORY = "createNumericIdAllocator";

/**
 * Files that still reach a process-wide mint, by count. The list only
 * shrinks: each entry names the sites that remain.
 */
const BASELINE: Readonly<Record<string, number>> = baseline;
const PACKAGE_SOURCE = /packages\/[^/]+\/src\//u;

const CORE_PACKAGE = "@stll/folio-core/";

/** The module an import names, as a repository path, or the specifier. */
const importedModule = (importer: string, specifier: string): string => {
  if (specifier.startsWith(CORE_PACKAGE))
    return `packages/core/src/${specifier.slice(CORE_PACKAGE.length)}`;
  if (!specifier.startsWith(".")) return specifier;
  return path.posix.join(path.posix.dirname(importer), specifier);
};
const mintsOf = (
  importer: string,
  source: unknown,
): ReadonlySet<string> | undefined => {
  if (!isNode(source) || typeof source.value !== "string") return undefined;
  const module = importedModule(importer, source.value);
  return PROCESS_MINTS.find(([owner]) => owner.test(module))?.[1];
};
const importedName = (specifier: AstNode): string | undefined => {
  const imported = specifier.imported;
  if (!isNode(imported)) return undefined;
  if (imported.type === "Identifier" && typeof imported.name === "string")
    return imported.name;
  return imported.type === "Literal" && typeof imported.value === "string"
    ? imported.value
    : undefined;
};
const FUNCTION_TYPES: ReadonlySet<string> = new Set([
  "FunctionDeclaration",
  "FunctionExpression",
  "ArrowFunctionExpression",
]);

/** The nodes under `node`, outside any function it contains. */
const moduleScopeNodes = function* (node: AstNode): Generator<AstNode> {
  yield node;
  for (const [key, value] of Object.entries(node)) {
    if (key === "parent") continue;
    for (const child of Array.isArray(value) ? value : [value])
      if (isNode(child) && !FUNCTION_TYPES.has(child.type))
        yield* moduleScopeNodes(child);
  }
};

/** The names a declaration's pattern binds, however it destructures. */
const boundNames = (pattern: unknown): string[] => {
  if (!isNode(pattern)) return [];
  switch (pattern.type) {
    case "Identifier":
      return typeof pattern.name === "string" ? [pattern.name] : [];
    case "ObjectPattern":
      return Array.isArray(pattern.properties)
        ? pattern.properties.flatMap((property) =>
            isNode(property)
              ? boundNames(
                  property.type === "RestElement"
                    ? property.argument
                    : property.value,
                )
              : [],
          )
        : [];
    case "ArrayPattern":
      return Array.isArray(pattern.elements)
        ? pattern.elements.flatMap(boundNames)
        : [];
    case "RestElement":
      return boundNames(pattern.argument);
    case "AssignmentPattern":
      return boundNames(pattern.left);
    default:
      return [];
  }
};

/** The name a member access reads, when it is static. */
const memberName = (node: AstNode): string | undefined => {
  const property = node.property;
  if (!isNode(property)) return undefined;
  if (node.computed !== true)
    return typeof property.name === "string" ? property.name : undefined;
  return typeof property.value === "string" ? property.value : undefined;
};

/** The identifier a member chain starts from (`a` in `a.b.c`). */
const rootName = (node: unknown): string | undefined => {
  let current = node;
  while (isNode(current) && current.type === "MemberExpression")
    current = current.object;
  return isNode(current) &&
    current.type === "Identifier" &&
    typeof current.name === "string"
    ? current.name
    : undefined;
};

export default {
  meta: { name: "folio-shared-id-space" },
  rules: {
    "no-process-mint": {
      meta: {
        type: "problem",
        messages: {
          processMint:
            "Ids of the shared `w:id` space come from the document's owner: the editing session, or docx-core `sharedSpaceIds` for a model document. A process-wide mint holds ids across documents. A file not migrated yet holds to its count in `.oxlint-plugins/folio-shared-id-space.baseline.json`, which only shrinks.",
          processAllocator:
            "An id allocator at module scope is shared by every document the process opens. Create it for the document it serves, from that document's ids.",
          staleBaseline:
            "This file holds fewer process-wide mints and allocators than `.oxlint-plugins/folio-shared-id-space.baseline.json` allows: lower its count to what remains.",
        },
      },
      create(context: RuleContext) {
        const filename = context.filename.replaceAll("\\", "/");
        // Lint fixtures copy package paths under test/__fixtures__; they
        // state their own expectations.
        const packageFile =
          PACKAGE_SOURCE.test(filename) && !filename.includes("/__fixtures__/");
        if (
          !packageFile &&
          !filename.includes("/__fixtures__/shared-id-space/")
        )
          return {};
        const relative = filename.slice(filename.indexOf("packages/"));
        const allowed = packageFile ? (BASELINE[relative] ?? 0) : 0;
        let seen = 0;
        const site = (
          node: unknown,
          messageId: "processMint" | "processAllocator",
        ) => {
          seen += 1;
          if (seen > allowed) context.report({ node, messageId });
        };
        // Collected from the whole module before any node is checked: a
        // getter may assign a binding declared below it, and an import may
        // follow its use.
        const moduleBindings = new Set<string>();
        const factoryNames = new Set([ALLOCATOR_FACTORY]);
        const collect = (program: AstNode) => {
          for (const node of moduleScopeNodes(program)) {
            if (node.type === "VariableDeclarator")
              for (const name of boundNames(node.id)) moduleBindings.add(name);
            if (
              node.type === "ImportSpecifier" &&
              importedName(node) === ALLOCATOR_FACTORY &&
              isNode(node.local) &&
              typeof node.local.name === "string"
            )
              factoryNames.add(node.local.name);
          }
        };
        // The factory under any local name, or read as a member of any
        // object (a namespace import, a re-export): it fails closed.
        const callsAllocatorFactory = (node: unknown): boolean => {
          if (!isNode(node) || node.type !== "CallExpression") return false;
          const callee = node.callee;
          if (!isNode(callee)) return false;
          if (callee.type === "Identifier")
            return (
              typeof callee.name === "string" && factoryNames.has(callee.name)
            );
          return (
            callee.type === "MemberExpression" &&
            memberName(callee) === ALLOCATOR_FACTORY
          );
        };
        let functionDepth = 0;
        const enterFunction = () => {
          functionDepth += 1;
        };
        const exitFunction = () => {
          functionDepth -= 1;
        };
        return {
          Program: (node: unknown) => {
            if (isNode(node)) collect(node);
          },
          ImportDeclaration: (node: unknown) => {
            if (!isNode(node) || !Array.isArray(node.specifiers)) return;
            const mints = mintsOf(relative, node.source);
            if (mints === undefined) return;
            for (const specifier of node.specifiers) {
              if (!isNode(specifier)) continue;
              const name = importedName(specifier);
              if (
                specifier.type === "ImportNamespaceSpecifier" ||
                (name !== undefined && mints.has(name))
              )
                site(specifier, "processMint");
            }
          },
          VariableDeclarator: (node: unknown) => {
            if (!isNode(node) || functionDepth > 0) return;
            if (callsAllocatorFactory(node.init))
              site(node, "processAllocator");
          },
          // A module binding, or a member of one, set to an allocator from
          // anywhere: a lazy getter keeps it for every document too.
          AssignmentExpression: (node: unknown) => {
            if (!isNode(node) || !callsAllocatorFactory(node.right)) return;
            const target = rootName(node.left);
            if (target !== undefined && moduleBindings.has(target))
              site(node, "processAllocator");
          },
          FunctionDeclaration: enterFunction,
          "FunctionDeclaration:exit": exitFunction,
          FunctionExpression: enterFunction,
          "FunctionExpression:exit": exitFunction,
          ArrowFunctionExpression: enterFunction,
          "ArrowFunctionExpression:exit": exitFunction,
          "Program:exit": (node: unknown) => {
            // The baseline names exactly the sites that remain: one fixed
            // without lowering its count would let a new one take its place.
            if (seen < allowed)
              context.report({ node, messageId: "staleBaseline" });
          },
        };
      },
    },
  },
};
