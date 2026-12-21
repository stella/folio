import { RUN_FORMATTING_MARK_NAMES } from "../packages/core/src/prosemirror/runFormattingMarkNames.ts";
import documentEditBaseline from "./folio-document-edits.baseline.json" with { type: "json" };
import baseline from "./folio-editor-commands.baseline.json" with { type: "json" };

/** Adapter commands enter the owning view's canonical journal before dispatch. */
type AstNode = Record<string, unknown> & { type: string };
type RuleContext = {
  filename: string;
  report: (descriptor: {
    node: unknown;
    messageId:
      | "rawCommand"
      | "staleBaseline"
      | "foreignOwner"
      | "rawRunFormattingCommand"
      | "nodeMarkupOwner"
      | "unownedDispatch"
      | "staleDocumentEditBaseline";
    data?: Record<string, string>;
  }) => void;
};
const isNode = (value: unknown): value is AstNode =>
  typeof value === "object" &&
  value !== null &&
  "type" in value &&
  typeof value.type === "string";
const named = (node: unknown, name: string) =>
  isNode(node) && node.type === "Identifier" && node.name === name;
const member = (node: unknown, name: string) =>
  isNode(node) &&
  node.type === "MemberExpression" &&
  node.computed !== true &&
  named(node.property, name);
const containsDispatch = (node: unknown): boolean => {
  if (!isNode(node)) return false;
  if (member(node, "dispatch")) return true;
  return Object.entries(node).some(([key, value]) => {
    if (["parent", "loc", "range"].includes(key)) return false;
    return Array.isArray(value)
      ? value.some(containsDispatch)
      : containsDispatch(value);
  });
};
const visit = (node: unknown, callback: (node: AstNode) => void): void => {
  if (!isNode(node)) return;
  callback(node);
  for (const [key, value] of Object.entries(node)) {
    if (["parent", "loc", "range"].includes(key)) continue;
    if (Array.isArray(value)) value.forEach((child) => visit(child, callback));
    else visit(value, callback);
  }
};
const stringValue = (node: unknown): string | undefined =>
  !isNode(node)
    ? undefined
    : node.type === "Literal" && typeof node.value === "string"
      ? node.value
      : node.type === "Identifier" && typeof node.name === "string"
        ? node.name
        : undefined;
/** Transaction methods that leave the document as it is. */
const SELECTION_STEPS = new Set([
  "setSelection",
  "setMeta",
  "scrollIntoView",
  "setStoredMarks",
  "addStoredMark",
  "removeStoredMark",
  "setTime",
]);
/**
 * A transaction provably changes no document: a state's `tr` itself, or a chain
 * of selection, meta and scroll steps on it. Anything else, a transaction
 * held in a variable included, may change the document.
 */
const selectionOnly = (node: unknown): boolean => {
  if (!isNode(node)) return false;
  if (node.type === "ChainExpression" || node.type === "TSNonNullExpression")
    return selectionOnly(node.expression);
  // A state's own fresh transaction: `state.tr` or `<expr>.state.tr`, not
  // a `.tr` some other object holds after building it.
  if (member(node, "tr"))
    return named(node.object, "state") || member(node.object, "state");
  return (
    node.type === "CallExpression" &&
    isNode(node.callee) &&
    node.callee.type === "MemberExpression" &&
    node.callee.computed !== true &&
    isNode(node.callee.property) &&
    typeof node.callee.property.name === "string" &&
    SELECTION_STEPS.has(node.callee.property.name) &&
    selectionOnly(node.callee.object)
  );
};
const nameOf = (node: unknown): string | undefined =>
  isNode(node) &&
  (node.type === "Identifier" || node.type === "PrivateIdentifier") &&
  typeof node.name === "string"
    ? node.name
    : stringValue(node);
/** The nearest named function around a node; anonymous callbacks belong to it. */
const enclosingFunction = (node: AstNode): string => {
  let current: unknown = node.parent;
  while (isNode(current)) {
    if (
      current.type === "FunctionDeclaration" ||
      current.type === "FunctionExpression" ||
      current.type === "ArrowFunctionExpression"
    ) {
      const parent = current.parent;
      const name =
        nameOf(current.id) ??
        (isNode(parent) && parent.type === "VariableDeclarator"
          ? nameOf(parent.id)
          : isNode(parent) &&
              (parent.type === "Property" ||
                parent.type === "MethodDefinition" ||
                parent.type === "PropertyDefinition")
            ? nameOf(parent.key)
            : undefined);
      if (name !== undefined) return name;
    }
    current = current.parent;
  }
  return "<module>";
};
/** Code that decides document edits, or hands them to the gate. */
const DOCUMENT_EDIT_OWNERS = [
  "packages/core/src/prosemirror/documentEdit.ts",
  "packages/core/src/prosemirror/executeEditorCommand.ts",
  "packages/core/src/controller/hiddenEditorManager.ts",
  "packages/core/src/controller/headerFooterEditorManager.ts",
  "packages/core/src/controller/noteEditorManager.ts",
];
/**
 * Functions that still dispatch a transaction that may change the document
 * outside {@link DOCUMENT_EDIT_OWNERS}, keyed `file#function`, by count. The
 * list only shrinks.
 */
const DOCUMENT_EDIT_BASELINE: Readonly<Record<string, number>> =
  documentEditBaseline;
const OWNER = "packages/core/src/controller/hiddenEditorManager.ts";
/** The editor managers that mount a view, and register its owners with it. */
const VIEW_OWNER_REGISTRANTS = [
  OWNER,
  "packages/core/src/controller/headerFooterEditorManager.ts",
  "packages/core/src/controller/noteEditorManager.ts",
];
const EXECUTOR = "packages/core/src/prosemirror/executeEditorCommand.ts";
/**
 * Package sources that still run a command against a view's own state and
 * dispatch, by count. Such a run skips the view's command owner, so a
 * canonical session refuses its transaction instead of taking the command's
 * intent. The list only shrinks.
 */
const BASELINE: Readonly<Record<string, number>> = baseline;
const PACKAGE_SOURCE =
  /packages\/(?:react|vue|core)\/src\/(?!.*(?:__tests__|\.test\.|\.spec\.))/u;
const ADAPTER_SOURCE = /packages\/(?:react|vue)\/src\//u;
const TEST_SOURCE = /(?:__tests__|\.test\.|\.spec\.)/u;
const REACT = "packages/react/src/components/DocxEditor.tsx";
const VUE = [
  "packages/vue/src/components/Toolbar.vue",
  "packages/vue/src/composables/useFormattingActions.ts",
];
export default {
  meta: { name: "folio-editor-commands" },
  rules: {
    "node-markup-owner": {
      meta: {
        type: "problem",
        messages: {
          nodeMarkupOwner:
            "Change a node's attrs through the core command that owns it (prosemirror/imageCommit, prosemirror/commands/image, prosemirror/tableResize), so every adapter applies the same merge and refusals.",
        },
      },
      create(context: RuleContext) {
        const filename = context.filename.replaceAll("\\", "/");
        if (!ADAPTER_SOURCE.test(filename) || TEST_SOURCE.test(filename))
          return {};
        return {
          CallExpression: (node: unknown) => {
            if (!isNode(node) || !isNode(node.callee)) return;
            const callee = node.callee;
            if (callee.type !== "MemberExpression") return;
            const property = callee.property;
            const method =
              callee.computed === true
                ? isNode(property) && property.type === "Literal"
                  ? property.value
                  : undefined
                : isNode(property) && property.type === "Identifier"
                  ? property.name
                  : undefined;
            if (method === "setNodeMarkup" || method === "setNodeAttribute")
              context.report({ node, messageId: "nodeMarkupOwner" });
          },
        };
      },
    },
    "command-owner-boundary": {
      meta: {
        type: "problem",
        messages: {
          rawCommand:
            "Execute commands through executeEditorCommand (or executeFirstEditorCommand), so the owning view classifies canonical intents before mutation. A file not migrated yet holds to its count in `.oxlint-plugins/folio-editor-commands.baseline.json`, which only shrinks.",
          staleBaseline:
            "This file runs fewer raw commands than `.oxlint-plugins/folio-editor-commands.baseline.json` allows: lower its count to what remains.",
          foreignOwner:
            "Only the editor managers register a view's owners (registerViewOwners); adapters execute commands against the selected view.",
        },
      },
      create(context: RuleContext) {
        const filename = context.filename.replaceAll("\\", "/");
        const react = filename.endsWith(REACT);
        const vue = VUE.some((path) => filename.endsWith(path));
        // Lint fixtures copy package paths under test/__fixtures__; they
        // state their own expectations.
        const packageFile =
          PACKAGE_SOURCE.test(filename) &&
          !filename.includes("/__fixtures__/") &&
          !filename.endsWith(OWNER) &&
          !filename.endsWith(EXECUTOR);
        const relative = filename.slice(filename.indexOf("packages/"));
        const allowed = BASELINE[relative] ?? 0;
        let seen = 0;
        let handlerDepth = 0;
        return {
          ImportDeclaration: (node: unknown) => {
            // A test registers owners to stand in for a session.
            if (
              !isNode(node) ||
              TEST_SOURCE.test(filename) ||
              VIEW_OWNER_REGISTRANTS.some((owner) => filename.endsWith(owner))
            )
              return;
            const source = node.source;
            if (
              !isNode(source) ||
              typeof source.value !== "string" ||
              !source.value.replace(/\.(?:ts|js)$/u, "").endsWith("viewOwners")
            )
              return;
            if (!Array.isArray(node.specifiers)) return;
            for (const specifier of node.specifiers) {
              if (
                isNode(specifier) &&
                (specifier.type === "ImportNamespaceSpecifier" ||
                  named(specifier.imported, "registerViewOwners"))
              )
                context.report({ node: specifier, messageId: "foreignOwner" });
            }
          },
          VariableDeclarator: (node: unknown) => {
            if (react && isNode(node) && named(node.id, "handleFormat"))
              handlerDepth++;
          },
          "VariableDeclarator:exit": (node: unknown) => {
            if (react && isNode(node) && named(node.id, "handleFormat"))
              handlerDepth--;
          },
          "Program:exit": (node: unknown) => {
            // The baseline names exactly the sites that remain: one fixed
            // without lowering its count would let a new one take its place.
            if (packageFile && seen < allowed)
              context.report({ node, messageId: "staleBaseline" });
          },
          CallExpression: (node: unknown) => {
            if (
              (!vue && !packageFile && handlerDepth === 0) ||
              !isNode(node) ||
              !Array.isArray(node.arguments)
            )
              return;
            const [state, dispatch] = node.arguments;
            if (
              !(member(state, "state") || named(state, "commandState")) ||
              !containsDispatch(dispatch)
            )
              return;
            // The adapters' formatting handlers allow none; any other package
            // source holds to its baseline.
            if (vue || handlerDepth > 0) {
              context.report({ node, messageId: "rawCommand" });
              return;
            }
            seen += 1;
            if (seen > allowed)
              context.report({ node, messageId: "rawCommand" });
          },
        };
      },
    },
    "document-edit-owner": {
      meta: {
        type: "problem",
        messages: {
          unownedDispatch:
            "Dispatch a transaction that may change the document through dispatchDocumentEdit (or refuseDocumentEdit), so the editor's gate decides it and the caller learns what became of it. Only `state.tr` with selection, meta and scroll steps may be dispatched directly. A function not migrated yet holds to its count under `{{site}}` in `.oxlint-plugins/folio-document-edits.baseline.json`, which only shrinks.",
          staleDocumentEditBaseline:
            "`{{site}}` dispatches fewer unowned transactions than `.oxlint-plugins/folio-document-edits.baseline.json` allows: lower its count to what remains.",
        },
      },
      create(context: RuleContext) {
        const filename = context.filename.replaceAll("\\", "/");
        if (
          !PACKAGE_SOURCE.test(filename) ||
          DOCUMENT_EDIT_OWNERS.some((owner) => filename.endsWith(owner))
        )
          return {};
        // Fixtures state their own expectations and hold no allowance.
        const fixture = filename.includes("/__fixtures__/");
        const relative = filename.slice(filename.indexOf("packages/"));
        const seen = new Map<string, number>();
        return {
          CallExpression: (node: unknown) => {
            if (
              !isNode(node) ||
              !member(node.callee, "dispatch") ||
              !Array.isArray(node.arguments) ||
              selectionOnly(node.arguments[0])
            )
              return;
            const key = `${relative}#${enclosingFunction(node)}`;
            const count = (seen.get(key) ?? 0) + 1;
            seen.set(key, count);
            if (fixture || count > (DOCUMENT_EDIT_BASELINE[key] ?? 0))
              context.report({
                node,
                messageId: "unownedDispatch",
                data: { site: key },
              });
          },
          "Program:exit": (node: unknown) => {
            if (fixture) return;
            // A fixed site left in the count would let a new one take its place.
            for (const [key, allowed] of Object.entries(DOCUMENT_EDIT_BASELINE))
              if (
                key.startsWith(`${relative}#`) &&
                (seen.get(key) ?? 0) < allowed
              )
                context.report({
                  node,
                  messageId: "staleDocumentEditBaseline",
                  data: { site: key },
                });
          },
        };
      },
    },
    "run-formatting-lock-boundary": {
      meta: {
        type: "problem",
        messages: {
          rawRunFormattingCommand:
            "Run-formatting commands must use withRunFormattingLock so direct execution and canonical intent planning share content-lock policy.",
        },
      },
      create(context: RuleContext) {
        const filename = context.filename.replaceAll("\\", "/");
        if (
          !filename.includes(
            "/packages/core/src/prosemirror/extensions/marks/",
          ) ||
          !filename.endsWith("Extension.ts")
        )
          return {};
        return {
          Program: (program: unknown) => {
            const bindings = new Set<string>();
            const markNames = new Set<string>();
            const calls: AstNode[] = [];
            visit(program, (node) => {
              if (
                node.type === "ImportDeclaration" &&
                Array.isArray(node.specifiers)
              ) {
                for (const specifier of node.specifiers) {
                  if (
                    isNode(specifier) &&
                    specifier.type === "ImportSpecifier" &&
                    stringValue(specifier.imported) ===
                      "withCanonicalCommand" &&
                    isNode(specifier.local) &&
                    typeof specifier.local.name === "string"
                  )
                    bindings.add(specifier.local.name);
                }
              }
              if (
                (node.type === "Property" ||
                  node.type === "PropertyDefinition") &&
                isNode(node.key) &&
                node.key.name === "schemaMarkName"
              ) {
                const markName = stringValue(node.value);
                if (markName) markNames.add(markName);
              }
            });
            visit(program, (node) => {
              if (
                node.type === "CallExpression" &&
                isNode(node.callee) &&
                node.callee.type === "Identifier" &&
                typeof node.callee.name === "string" &&
                bindings.has(node.callee.name)
              )
                calls.push(node);
            });
            if (
              ![...markNames].some((name) =>
                RUN_FORMATTING_MARK_NAMES.has(name),
              )
            )
              return;
            for (const node of calls)
              context.report({ node, messageId: "rawRunFormattingCommand" });
          },
        };
      },
    },
  },
};
