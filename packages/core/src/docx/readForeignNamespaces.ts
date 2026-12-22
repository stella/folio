import {
  claimForeignNamespaces,
  type DocxPackage,
  type ForeignNamespaces,
} from "@stll/docx-core/model";

import {
  readBodyNamespaceBindings,
  readRootNamespaceBindings,
} from "./serializer/partNamespaces";

const WORDPROCESSING_PART = /^word\/[^/]+\.xml$/iu;

/**
 * The package's foreign attribute namespaces, one prefix per URI across every
 * part, none a kept start tag binds to another URI. Runs once per read, after
 * every part is parsed, on records the read still owns outright.
 */
export const readForeignNamespaces = (
  pkg: DocxPackage | undefined,
  partXml: ReadonlyMap<string, string>,
): ForeignNamespaces | undefined => {
  if (pkg === undefined) return undefined;
  const rootBindings = new Map<string, Set<string>>();
  for (const [path, xml] of partXml) {
    if (!WORDPROCESSING_PART.test(path)) continue;
    // The start tags a replay keeps: the root, and the body when there is one.
    for (const bindings of [
      readRootNamespaceBindings(xml),
      readBodyNamespaceBindings(xml),
    ])
      for (const [prefix, uri] of bindings) {
        const bound = rootBindings.get(prefix);
        if (bound === undefined) rootBindings.set(prefix, new Set([uri]));
        else bound.add(uri);
      }
  }
  return claimForeignNamespaces({
    records: pkg,
    conflicts: (prefix, uri) => {
      const bound = rootBindings.get(prefix);
      return bound !== undefined && (bound.size !== 1 || !bound.has(uri));
    },
  });
};

/** A freshly parsed part must compare under the same prefix assignment as the
 * document. A local spelling difference alone must never trigger a splice. */
export const sourceWithDocumentPrefixes = <T>(
  records: T,
  pkg: DocxPackage,
): T => {
  const claimed = pkg.foreignNamespaces;
  if (claimed !== undefined && claimed.prefixes.size > 0)
    claimForeignNamespaces({ records, ...claimed });
  return records;
};
