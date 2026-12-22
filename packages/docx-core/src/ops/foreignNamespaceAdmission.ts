import { Result } from "better-result";

import type { Document } from "../model/document";
import {
  assignForeignNamespacePrefixes,
  foreignAttributesOf,
  type ForeignNamespaces,
  spellForeignNamespacePrefixes,
} from "../model/foreignNamespaces";
import { isAdmissiblePreservedAttribute } from "../model/preservedMarkup";
import { cloneModel } from "./modelClone";
import { DOCUMENT_OP_REFUSAL_REASONS, DocumentOpRefusal } from "./refusal";
import { DOCUMENT_OP_TYPES, type DocumentOp } from "./types";

const NO_FOREIGN_NAMESPACES: ForeignNamespaces = {
  prefixes: new Map(),
};

const FOREIGN_NAMESPACE_COMPATIBILITIES: ReadonlySet<unknown> = new Set([
  "ignorable",
  "required",
]);

/**
 * A model field holding an element's attribute remainder: `preservedAttributes`,
 * or one named for the part of the element it rides (`spacingPreservedAttributes`).
 */
const isPreservedAttributeSlot = (key: string): boolean =>
  key === "preservedAttributes" || key.endsWith("PreservedAttributes");

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isOptionalString = (value: unknown): value is string | undefined =>
  value === undefined || typeof value === "string";

/**
 * Whether `entry` is a remainder record a save can write once admission has
 * assigned its foreign prefix. An op from the wire carries these inside
 * records it bounds only as JSON, so the shape is checked here too.
 */
const isAdmissibleEntry = (entry: unknown): boolean => {
  if (!isRecord(entry)) return false;
  const { namespace, name, value, foreignNamespace } = entry;
  if (
    typeof name !== "string" ||
    typeof value !== "string" ||
    !isOptionalString(namespace)
  )
    return false;
  const named = namespace === undefined ? { name } : { namespace, name };
  if (foreignNamespace === undefined)
    return isAdmissiblePreservedAttribute(named);
  if (
    !isRecord(foreignNamespace) ||
    typeof foreignNamespace["preferredPrefix"] !== "string" ||
    !FOREIGN_NAMESPACE_COMPATIBILITIES.has(foreignNamespace["compatibility"])
  )
    return false;
  return isAdmissiblePreservedAttribute({
    ...named,
    foreignNamespace: { preferredPrefix: foreignNamespace["preferredPrefix"] },
  });
};

const childrenOf = (node: object): readonly unknown[] => {
  if (node instanceof Map) return [...node.values()];
  if (Array.isArray(node)) return node;
  return Object.values(node);
};

/**
 * The property patches `op` carries, where `null` removes a key. Anywhere
 * else a slot holds a list or nothing: a model record holding `null` would
 * reach the save. An op type missing here has its removals refused, never
 * written.
 */
const patchesOf = (op: DocumentOp): readonly unknown[] => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
      return [op.patch, op.expected];
    case DOCUMENT_OP_TYPES.SET_CELL_PROPS:
      return Array.isArray(op.cells)
        ? op.cells.flatMap((cell) => (isRecord(cell) ? [cell["patch"]] : []))
        : [];
    case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
    case DOCUMENT_OP_TYPES.SET_ROW_PROPS:
    case DOCUMENT_OP_TYPES.SET_TABLE_PROPS:
      return [op.patch];
    default:
      return [];
  }
};

/** Whether every attribute remainder `op` holds is admissible. */
const holdsOnlyAdmissibleAttributes = (op: DocumentOp): boolean => {
  const patches = new Set(patchesOf(op));
  const seen = new Set<object>();
  const stack: unknown[] = [op];
  while (stack.length > 0) {
    const node = stack.pop();
    if (
      typeof node !== "object" ||
      node === null ||
      seen.has(node) ||
      node instanceof ArrayBuffer ||
      ArrayBuffer.isView(node)
    )
      continue;
    seen.add(node);
    if (!(node instanceof Map) && !Array.isArray(node)) {
      const removes = patches.has(node);
      for (const [key, slot] of Object.entries(node))
        if (
          isPreservedAttributeSlot(key) &&
          slot !== undefined &&
          !(removes && slot === null) &&
          !(Array.isArray(slot) && slot.every(isAdmissibleEntry))
        )
          return false;
    }
    stack.push(...childrenOf(node));
  }
  return true;
};

type AdmittedForeignNamespaces = {
  document: Document;
  op: DocumentOp;
};

/**
 * `op` made to write each foreign namespace under the prefix `document`
 * gives it, and `document` extended with any URI it did not yet write; or a
 * refusal when the op carries an attribute remainder a save could not write.
 *
 * The one way remainder records enter a document after its read: every op
 * passes through here before it applies, so a save never refuses what an op
 * brought in. Pure over (the document's prefixes, the op), numbering in op
 * order, so peers applying the same ops derive the same prefixes. The op is
 * copied only when an entry in it spells another prefix; the document only
 * when it gains one.
 */
export const admitForeignNamespaces = (
  document: Document,
  op: DocumentOp,
): Result<AdmittedForeignNamespaces, DocumentOpRefusal> => {
  if (!holdsOnlyAdmissibleAttributes(op))
    return Result.err(
      new DocumentOpRefusal({
        message:
          "A preserved attribute needs an XML local name, no namespace or one a part can bind, and a foreignNamespace record exactly when its namespace is not a canonical one.",
        reason: DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION,
        opType: op.type,
      }),
    );
  const incoming = foreignAttributesOf(op);
  if (incoming.length === 0) return Result.ok({ document, op });
  const current = document.package.foreignNamespaces ?? NO_FOREIGN_NAMESPACES;
  const assignment = assignForeignNamespacePrefixes({
    prefixes: current.prefixes,
    attributes: incoming,
  });
  const admittedDocument: Document =
    assignment.prefixes === current.prefixes
      ? document
      : {
          ...document,
          package: {
            ...document.package,
            foreignNamespaces: {
              prefixes: assignment.prefixes,
            },
          },
        };
  if (!assignment.renamed) return Result.ok({ document: admittedDocument, op });
  const copy = cloneModel(op);
  spellForeignNamespacePrefixes(
    foreignAttributesOf(copy),
    assignment.prefixFor,
  );
  return Result.ok({ document: admittedDocument, op: copy });
};
