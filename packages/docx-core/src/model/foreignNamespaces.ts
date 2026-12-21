/**
 * One prefix per foreign attribute namespace, across a whole document.
 *
 * An attribute whose namespace the canonical table cannot spell keeps its URI
 * in the remainder, with the prefix its source spelled. The document holds the
 * prefix each such URI is written under, so a record moved between parts of
 * the same document never meets another record that spells the same prefix
 * for a different URI. A read assigns the prefixes once, after every part is
 * parsed; records reach a document from outside it only through an op, whose
 * owner renumbers what the op brings against the document's prefixes.
 *
 * Every function here is a pure function of its inputs, walked in the order
 * the input holds its records, so collaboration peers applying the same ops
 * derive the same prefixes.
 */

import { OOXML_NS, type OoxmlPrefix } from "../xml/xmlNamespaceContext";
import type { WritableRecord } from "./deepReadonly";
import type { ForeignNamespace, PreservedAttribute } from "./preservedMarkup";

/**
 * Extension prefixes a rebuilt part binds from its own table, beyond the ones
 * the parser resolves. With the parser's, they are every prefix a rebuilt part
 * may declare without consulting the source.
 */
const EXTENSION_NAMESPACE_PREFIXES = [
  "cx",
  "cx1",
  "cx2",
  "cx3",
  "cx4",
  "cx5",
  "cx6",
  "cx7",
  "cx8",
  "aink",
  "am3d",
  "oel",
  "w10",
  "w16",
  "w16cex",
  "w16cid",
  "w16du",
  "w16sdtdh",
  "w16se",
  "folio",
  "wpi",
  "wne",
] as const;

/** A prefix a rebuilt part binds from its own table, never to a foreign URI. */
export type CanonicalNamespacePrefix =
  OoxmlPrefix | (typeof EXTENSION_NAMESPACE_PREFIXES)[number];

/** What a prefix a document writes a foreign namespace under binds. */
export type ForeignNamespaceBinding = {
  readonly uri: string;
  /**
   * `ignorable` once any attribute in the namespace was ignorable where it
   * was read: a consumer that predates it must be told to skip all of them.
   */
  readonly compatibility: ForeignNamespace["compatibility"];
};

/**
 * What each prefix a document writes a foreign namespace under binds, in the
 * order the prefixes were assigned.
 */
export type ForeignNamespacePrefixes = ReadonlyMap<
  string,
  ForeignNamespaceBinding
>;

/** The URIs each prefix is bound to on the part roots a save keeps. */
export type RootNamespaceBindings = ReadonlyMap<string, ReadonlySet<string>>;

/** A document's foreign attribute namespaces: derived at read, extended by ops. */
export type ForeignNamespaces = {
  readonly prefixes: ForeignNamespacePrefixes;
  /**
   * Fixed at read. A prefix a kept root binds to one URI goes to that URI
   * only; one bound to several goes to none, so a kept root never meets a
   * record that spells its prefix for another URI.
   */
  readonly rootBindings: RootNamespaceBindings;
};

/** A remainder entry whose namespace the canonical table cannot spell. */
export type ForeignAttribute = PreservedAttribute &
  WritableRecord & {
    namespace: string;
    foreignNamespace: ForeignNamespace;
  };

const RESERVED_PREFIXES: ReadonlySet<string> = new Set([
  ...Object.keys(OOXML_NS),
  ...EXTENSION_NAMESPACE_PREFIXES,
  "xml",
  "xmlns",
]);

const NC_NAME = /^[\p{L}_][\p{L}\p{M}\p{N}._\-\u{00B7}\u{203F}-\u{2040}]*$/u;

/** XML reserves every prefix that starts with `xml`, in any case. */
const XML_RESERVED_PREFIX = /^xml/iu;

const FALLBACK_PREFIX = "ns";

const isForeignAttribute = (value: object): value is ForeignAttribute =>
  "foreignNamespace" in value &&
  typeof value.foreignNamespace === "object" &&
  value.foreignNamespace !== null &&
  "namespace" in value &&
  typeof value.namespace === "string";

const childrenOf = (node: object): readonly unknown[] => {
  if (node instanceof Map) return [...node.values()];
  if (Array.isArray(node)) return node;
  return Object.values(node);
};

/**
 * Every foreign remainder entry `value` holds, in the order its arrays, maps
 * and records hold them.
 */
export const foreignAttributesOf = (value: unknown): ForeignAttribute[] => {
  const found: ForeignAttribute[] = [];
  const seen = new Set<object>();
  // An explicit stack, children pushed in reverse, walks document order
  // without recursing as deep as the content nests.
  const stack: unknown[] = [value];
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
    if (isForeignAttribute(node)) {
      found.push(node);
      continue;
    }
    const children = childrenOf(node);
    for (let index = children.length - 1; index >= 0; index -= 1)
      stack.push(children[index]);
  }
  return found;
};

type AssignForeignNamespacePrefixesOptions = {
  /** What the document already writes, which an assignment only extends. */
  readonly prefixes: ForeignNamespacePrefixes;
  readonly attributes: readonly ForeignAttribute[];
  readonly rootBindings: RootNamespaceBindings;
};

type ForeignNamespacePrefixAssignment = {
  readonly prefixes: ForeignNamespacePrefixes;
  /** The prefix each URI the attributes name is written under. */
  readonly prefixFor: ReadonlyMap<string, string>;
  /** Whether some attribute spells a prefix other than its URI's. */
  readonly renamed: boolean;
};

/**
 * The prefix each URI is written under: the one the document already gives
 * it, else the first spelling an attribute carries when nothing holds it,
 * else that spelling numbered from 2.
 */
export const assignForeignNamespacePrefixes = ({
  prefixes,
  attributes,
  rootBindings,
}: AssignForeignNamespacePrefixesOptions): ForeignNamespacePrefixAssignment => {
  const prefixFor = new Map<string, string>();
  const taken = new Set<string>(RESERVED_PREFIXES);
  for (const [prefix, { uri }] of prefixes) {
    taken.add(prefix);
    if (!prefixFor.has(uri)) prefixFor.set(uri, prefix);
  }
  const available = (prefix: string, uri: string): boolean => {
    if (taken.has(prefix)) return false;
    const bound = rootBindings.get(prefix);
    return bound === undefined || (bound.size === 1 && bound.has(uri));
  };
  let next: Map<string, ForeignNamespaceBinding> | undefined;
  let renamed = false;
  for (const { namespace, foreignNamespace } of attributes) {
    let prefix = prefixFor.get(namespace);
    if (prefix === undefined) {
      const spelled =
        NC_NAME.test(foreignNamespace.preferredPrefix) &&
        !XML_RESERVED_PREFIX.test(foreignNamespace.preferredPrefix)
          ? foreignNamespace.preferredPrefix
          : FALLBACK_PREFIX;
      prefix = spelled;
      for (let suffix = 2; !available(prefix, namespace); suffix += 1)
        prefix = `${spelled}${suffix}`;
      taken.add(prefix);
      prefixFor.set(namespace, prefix);
      next ??= new Map(prefixes);
      next.set(prefix, {
        uri: namespace,
        compatibility: foreignNamespace.compatibility,
      });
    } else if (
      foreignNamespace.compatibility === "ignorable" &&
      (next ?? prefixes).get(prefix)?.compatibility === "required"
    ) {
      next ??= new Map(prefixes);
      next.set(prefix, { uri: namespace, compatibility: "ignorable" });
    }
    renamed ||= prefix !== foreignNamespace.preferredPrefix;
  }
  return { prefixes: next ?? prefixes, prefixFor, renamed };
};

type ClaimForeignNamespacesOptions = {
  /** Records the caller owns outright: a fresh read, or a new package. */
  readonly records: unknown;
  readonly rootBindings: RootNamespaceBindings;
};

/**
 * A new package's foreign namespaces, one prefix per URI across `records`,
 * with each entry made to spell its URI's prefix in place. The one way a
 * package that did not pass through an op starts its prefix map. Prefixes
 * follow the order the records hold their entries in, so the same records
 * always give the same prefixes. `undefined` when there is nothing to hold.
 */
export const claimForeignNamespaces = ({
  records,
  rootBindings,
}: ClaimForeignNamespacesOptions): ForeignNamespaces | undefined => {
  const attributes = foreignAttributesOf(records);
  if (attributes.length === 0 && rootBindings.size === 0) return undefined;
  const assignment = assignForeignNamespacePrefixes({
    prefixes: new Map(),
    attributes,
    rootBindings,
  });
  if (assignment.renamed)
    spellForeignNamespacePrefixes(attributes, assignment.prefixFor);
  return { prefixes: assignment.prefixes, rootBindings };
};

/**
 * Make every entry spell the prefix `prefixFor` gives its URI, in place. Only
 * for records the caller owns outright: a fresh read, or an op's own copy.
 */
export const spellForeignNamespacePrefixes = (
  attributes: readonly ForeignAttribute[],
  prefixFor: ReadonlyMap<string, string>,
): void => {
  for (const attribute of attributes) {
    const prefix = prefixFor.get(attribute.namespace);
    if (prefix !== undefined)
      attribute.foreignNamespace.preferredPrefix = prefix;
  }
};
