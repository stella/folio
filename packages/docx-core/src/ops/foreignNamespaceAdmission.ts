import type { Document } from "../model/document";
import {
  assignForeignNamespacePrefixes,
  foreignAttributesOf,
  type ForeignNamespaces,
  spellForeignNamespacePrefixes,
} from "../model/foreignNamespaces";
import { cloneModel } from "./modelClone";

const NO_FOREIGN_NAMESPACES: ForeignNamespaces = {
  prefixes: new Map(),
  rootBindings: new Map(),
};

type AdmittedForeignNamespaces<Payload> = {
  document: Document;
  payload: Payload;
};

/**
 * `payload` made to write each foreign namespace under the prefix `document`
 * gives it, and `document` extended with any URI it did not yet write.
 *
 * The one way foreign records enter a document after its read: every op
 * passes through here before it applies. Pure over (the document's prefixes,
 * the payload), numbering in payload order, so peers applying the same ops
 * derive the same prefixes. The payload is copied only when an entry in it
 * spells another prefix; the document only when it gains one.
 */
export const admitForeignNamespaces = <Payload>(
  document: Document,
  payload: Payload,
): AdmittedForeignNamespaces<Payload> => {
  const incoming = foreignAttributesOf(payload);
  if (incoming.length === 0) return { document, payload };
  const current = document.package.foreignNamespaces ?? NO_FOREIGN_NAMESPACES;
  const assignment = assignForeignNamespacePrefixes({
    prefixes: current.prefixes,
    attributes: incoming,
    rootBindings: current.rootBindings,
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
              rootBindings: current.rootBindings,
            },
          },
        };
  if (!assignment.renamed) return { document: admittedDocument, payload };
  const copy = cloneModel(payload);
  spellForeignNamespacePrefixes(
    foreignAttributesOf(copy),
    assignment.prefixFor,
  );
  return { document: admittedDocument, payload: copy };
};
