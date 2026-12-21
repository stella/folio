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
const callsAllocatorFactory = (node: unknown): boolean =>
  isNode(node) &&
  node.type === "CallExpression" &&
  isNode(node.callee) &&
  node.callee.type === "Identifier" &&
  node.callee.name === ALLOCATOR_FACTORY;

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
        const moduleBindings = new Set<string>();
        let functionDepth = 0;
        const enterFunction = () => {
          functionDepth += 1;
        };
        const exitFunction = () => {
          functionDepth -= 1;
        };
        return {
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
            if (isNode(node.id) && typeof node.id.name === "string")
              moduleBindings.add(node.id.name);
            if (callsAllocatorFactory(node.init))
              site(node, "processAllocator");
          },
          AssignmentExpression: (node: unknown) => {
            if (
              isNode(node) &&
              isNode(node.left) &&
              node.left.type === "Identifier" &&
              typeof node.left.name === "string" &&
              moduleBindings.has(node.left.name) &&
              callsAllocatorFactory(node.right)
            )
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
