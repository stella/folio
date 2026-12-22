import { panic } from "better-result";

import { escapeXmlAttribute } from "@stll/docx-core";
import {
  claimForeignNamespaces,
  DOCX_CONFORMANCE_CLASSES,
  foreignAttributesOf,
  type ForeignNamespaces,
} from "@stll/docx-core/model";
import {
  getXmlSourceRange,
  parseStreamingXml,
  parseStreamingXmlWithSourceRanges,
  wellFormedXmlIssue,
} from "@stll/docx-core/xml";

import type { BlockContent, DocumentBody } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import {
  type SerializedPart,
  spliceXml,
  type XmlSplice,
} from "./selectiveXmlPatch";
import {
  OOXML_NAMESPACES,
  readRootNamespaceBindings,
  usedNamespacePrefixes,
  writtenPrefixBindings,
} from "./serializer/partNamespaces";
import { TRANSITIONAL_NAMESPACE_BY_STRICT_URI } from "./strictValueEncodings.gen";
import {
  captureSourceProfileXml,
  hasReplayOpeningDeclarations,
  isSafeCapturedXmlDocument,
  isSafeCompactReplayFragment,
  prepareCompactReplaySuffix,
} from "./verbatimCapture";
import {
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespacePrefix,
  getNamespaceUri,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
  type XmlNamespaceScope,
} from "./xmlParser";

/**
 * What a block saves as, for telling whether it changed: the block without
 * the list marker a paragraph's numbering computes, which no save writes. An
 * edit elsewhere in the list renumbers it; the paragraph itself is unchanged
 * and keeps its source.
 */
const savedFingerprint = (value: unknown): string => {
  if (value === null || value === undefined) return "null";
  if (Array.isArray(value)) return `[${value.map(savedFingerprint).join(",")}]`;
  if (typeof value !== "object") return JSON.stringify(value) ?? "null";
  const paragraph = "type" in value && value.type === "paragraph";
  const entries = Object.entries(value)
    .filter(
      ([key, entry]) =>
        entry !== undefined && !(paragraph && key === "listRendering"),
    )
    .toSorted(([left], [right]) => left.localeCompare(right));
  return `{${entries
    .map(([key, entry]) => `${JSON.stringify(key)}:${savedFingerprint(entry)}`)
    .join(",")}}`;
};

const BLOCK_ELEMENT_NAMES = {
  paragraph: "p",
  table: "tbl",
  blockSdt: "sdt",
  blockCustomXml: "customXml",
  preservedBlock: null,
  bookmarkStart: "bookmarkStart",
  bookmarkEnd: "bookmarkEnd",
  commentRangeStart: "commentRangeStart",
  commentRangeEnd: "commentRangeEnd",
  moveFromRangeStart: "moveFromRangeStart",
  moveFromRangeEnd: "moveFromRangeEnd",
  moveToRangeStart: "moveToRangeStart",
  moveToRangeEnd: "moveToRangeEnd",
} as const satisfies Record<BlockContent["type"], string | null>;
type ModelMatchOptions = {
  value: BlockContent | undefined;
  element: XmlElement;
  mode: "source" | "generated";
};
const modelMatchesElement = ({
  value,
  element,
  mode,
}: ModelMatchOptions): boolean => {
  if (value === undefined) return false;
  // The parser projects a supported AlternateContent branch as one block;
  // source cardinality and the trusted baseline preserve its outer carrier.
  if (
    mode === "source" &&
    getLocalName(element.name) === "AlternateContent" &&
    getNamespaceUri(element) ===
      "http://schemas.openxmlformats.org/markup-compatibility/2006" &&
    (value.type === "paragraph" || value.type === "table")
  )
    return true;
  const name = BLOCK_ELEMENT_NAMES[value.type];
  if (name !== null)
    return (
      getLocalName(element.name) === name &&
      WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "")
    );
  if (value.type !== "preservedBlock") return false;
  const parsed = parseStreamingXmlWithSourceRanges(
    value.xml,
    element.namespaceScope,
  );
  if (parsed.status !== "parsed") return false;
  const roots = getChildElements(parsed.value);
  const root = roots.at(0);
  const normalize = (uri: string | undefined) =>
    uri === undefined
      ? undefined
      : (TRANSITIONAL_NAMESPACE_BY_STRICT_URI.get(uri) ?? uri);
  return (
    roots.length === 1 &&
    root !== undefined &&
    getLocalName(root.name) === getLocalName(element.name) &&
    normalize(getNamespaceUri(root)) === normalize(getNamespaceUri(element))
  );
};
// The first XML token includes quoted delimiters. Materializing only changes
// the opening tag, so there is no need to scan or collect the remaining tokens.
const XML_TOKEN =
  /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(?:"[^"]*"|'[^']*'|[^'">])*>/u;
const XML_ATTRIBUTE = /([^\s=<>/]+)(\s*=\s*)(["'])(.*?)\3/gsu;

type XmlRange = { readonly start: number; readonly end: number };
type StoryBlock = {
  readonly element: XmlElement;
  readonly start: number;
  readonly end: number;
};
/** A story element and its block children; offsets index the XML it was read from. */
type ReadStory = {
  readonly root: XmlElement;
  readonly blocks: readonly StoryBlock[];
  readonly range: XmlRange;
};

const storyOfElement = (
  root: XmlElement,
  ignoredChild?: string,
): ReadStory | null => {
  if (!WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(root) ?? ""))
    return null;
  if (
    root.elements?.some(
      (child) =>
        child.type === "text" && String(child.text ?? "").trim() !== "",
    )
  )
    return null;
  const children = getChildElements(root);
  const blocks = [];
  for (const element of children) {
    if (
      getLocalName(element.name) === ignoredChild &&
      WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "")
    )
      continue;
    const range = getXmlSourceRange(element);
    if (!range) return null;
    blocks.push({ element, ...range });
  }
  const range = getXmlSourceRange(root);
  return range ? { root, blocks, range } : null;
};

const readStory = (
  xml: string,
  scope?: XmlNamespaceScope,
  ignoredChild?: string,
): ReadStory | null => {
  const parsed = parseStreamingXmlWithSourceRanges(xml, scope);
  if (parsed.status !== "parsed") return null;
  const roots = getChildElements(parsed.value);
  const root = roots.at(0);
  if (roots.length !== 1 || !root) return null;
  return storyOfElement(root, ignoredChild);
};

const effectiveBindings = (element: XmlElement): Map<string, string> => {
  const bindings = new Map<string, string>();
  let scope = element.namespaceScope;
  while (scope) {
    for (const [prefix, uri] of scope.bindings)
      if (!bindings.has(prefix)) bindings.set(prefix, uri);
    scope = scope.parent;
  }
  return bindings;
};

/**
 * What the part a fragment is replayed into already declares where the
 * fragment goes: its in-scope namespace bindings and the namespaces its
 * markup compatibility already ignores, by URI, as each declaration resolves.
 */
export type ReplayDestination = {
  readonly bindings: ReadonlyMap<string, string>;
  readonly ignorableUris: ReadonlySet<string>;
};

/**
 * The declarations one replay's fragments need that their destination lacks,
 * gathered for the kept root start tag instead of repeated on every fragment.
 * Created per replay: a fragment the replay then drops leaves an unused
 * declaration at worst, never an unbound prefix.
 */
export type KeptRootPlacement = {
  readonly type: "root";
  /** The kept root's qualified name, which a refusal names. */
  readonly root: string;
  readonly bindings: Map<string, string>;
  /** Prefixes among `bindings` the destination must also ignore. */
  readonly ignorable: Set<string>;
};

export const createKeptRootPlacement = (root: string): KeptRootPlacement => ({
  type: "root",
  root,
  bindings: new Map(),
  ignorable: new Set(),
});

/**
 * Declarations stay on each fragment: only for a caller that copies a fixed,
 * small number of elements verbatim, where a declaration repeats at most that
 * many times. Model records never take this path.
 */
export const PER_FRAGMENT_DECLARATIONS: { readonly type: "fragment" } = {
  type: "fragment",
};

export type FragmentPlacement =
  KeptRootPlacement | typeof PER_FRAGMENT_DECLARATIONS;

const MARKUP_COMPATIBILITY_URI =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";

type KeptRootSplicesOptions = {
  sourceXml: string;
  /** Offset of the kept root's start tag in `sourceXml`. */
  rootStart: number;
  placement: KeptRootPlacement;
};

/**
 * Splices adding `placement` to the kept root start tag: each declaration
 * after the element name, each ignorable prefix at the end of the root's own
 * `mc:Ignorable` (or in one the splices add). Nothing else in the tag moves.
 * `null` when the root already binds a placed prefix, which a placement never
 * asks for, or when no compatibility prefix is free.
 */
export const keptRootSplices = ({
  sourceXml,
  rootStart,
  placement,
}: KeptRootSplicesOptions): XmlSplice[] | null => {
  if (placement.bindings.size === 0) return [];
  const token = new RegExp(XML_TOKEN.source, "uy");
  token.lastIndex = rootStart;
  const tag = token.exec(sourceXml)?.[0];
  const name = tag === undefined ? undefined : /^<[^\s/>]+/u.exec(tag)?.[0];
  if (tag === undefined || name === undefined) return null;
  const declared = new Map<string, string>();
  const attributes = [...tag.slice(name.length).matchAll(XML_ATTRIBUTE)];
  for (const [, attribute = "", , , value = ""] of attributes)
    if (attribute.startsWith("xmlns:")) declared.set(attribute.slice(6), value);
  const declarations: string[] = [];
  for (const [prefix, uri] of placement.bindings) {
    if (declared.has(prefix)) return null;
    declarations.push(` xmlns:${prefix}="${escapeXmlAttribute(uri)}"`);
  }
  const splices: XmlSplice[] = [];
  if (placement.ignorable.size > 0) {
    const bound = [...declared, ...placement.bindings].find(
      ([, uri]) => uri === MARKUP_COMPATIBILITY_URI,
    )?.[0];
    const compatibility =
      bound ??
      (declared.has("mc") || placement.bindings.has("mc") ? null : "mc");
    if (compatibility === null) return null;
    if (bound === undefined)
      declarations.push(` xmlns:mc="${MARKUP_COMPATIBILITY_URI}"`);
    const existing = attributes.find(
      ([, attribute = ""]) =>
        getLocalName(attribute) === "Ignorable" &&
        declared.get(getNamespacePrefix(attribute) ?? "") ===
          MARKUP_COMPATIBILITY_URI,
    );
    const listed = new Set(existing?.[4]?.split(/\s+/u) ?? []);
    const added = [...placement.ignorable].filter(
      (prefix) => !listed.has(prefix),
    );
    if (existing === undefined)
      declarations.push(
        ` ${compatibility}:Ignorable="${escapeXmlAttribute(added.join(" "))}"`,
      );
    else if (added.length > 0) {
      // The closing quote of the root's own attribute value.
      const valueEnd =
        rootStart + name.length + existing.index + existing[0].length - 1;
      splices.push({
        start: valueEnd,
        end: valueEnd,
        newXml: `${listed.size > 0 && existing[4] !== "" ? " " : ""}${escapeXmlAttribute(added.join(" "))}`,
      });
    }
  }
  const nameEnd = rootStart + name.length;
  splices.push({ start: nameEnd, end: nameEnd, newXml: declarations.join("") });
  return splices;
};

/**
 * Check the attributes this part writes. Only a conflicting spelling needs
 * a serialization copy. Keep the document's other spellings reserved.
 */
type PartSpelling<Model> = {
  model: Model;
  claimed: ForeignNamespaces | undefined;
  attributes?: ReturnType<typeof foreignAttributesOf>;
  bindings: ReadonlyMap<string, string> | undefined;
  bodyBindings?: ReadonlyMap<string, string> | undefined;
};
export const spelledForKeptRoot = <Model>({
  model,
  claimed,
  attributes,
  bindings,
  bodyBindings,
}: PartSpelling<Model>): Model => {
  const hasForeignBinding = (
    scope: ReadonlyMap<string, string> | undefined,
  ) => {
    if (scope)
      for (const prefix of scope.keys())
        if (!Object.hasOwn(OOXML_NAMESPACES, prefix)) return true;
    return false;
  };
  if (!hasForeignBinding(bindings) && !hasForeignBinding(bodyBindings))
    return model;
  const conflicts = (prefix: string, uri: string): boolean => {
    const root = bindings?.get(prefix);
    const body = bodyBindings?.get(prefix);
    return (
      (root !== undefined && root !== uri) ||
      (body !== undefined && body !== uri)
    );
  };
  const records = attributes ?? foreignAttributesOf(model);
  if (
    !records.some(({ namespace, foreignNamespace }) =>
      conflicts(foreignNamespace.preferredPrefix, namespace),
    )
  )
    return model;
  const safe = new Map(claimed?.prefixes);
  for (const [prefix, { uri }] of safe)
    if (conflicts(prefix, uri)) safe.delete(prefix);
  const copy = structuredClone(model);
  claimForeignNamespaces({ records: copy, prefixes: safe, conflicts });
  return copy;
};

type KeptRootBindingsOptions = {
  /** A kept part that markup the serializer wrote from `model` was spliced into. */
  xml: string;
  partPath: string;
  model: unknown;
};

/**
 * `xml` with each prefix the serializer writes, used in `xml` and not bound
 * on its kept root, declared there, and listed in the root's `mc:Ignorable`
 * when ignorable: the root placement a replay makes, for a splice that copied
 * serialized markup in as written. A prefix the serializer does not write is
 * left as found, for the save's output check to judge.
 */
export const withKeptRootBindings = ({
  xml,
  partPath,
  model,
}: KeptRootBindingsOptions): string => {
  const rootBindings = readRootNamespaceBindings(xml);
  const missing = [...usedNamespacePrefixes(xml)].filter(
    (prefix) => !rootBindings.has(prefix),
  );
  // A prefix the root leaves out may be bound where it is used, as on a
  // self-bound fragment; only a part that does not read as is gets more.
  if (
    missing.length === 0 ||
    wellFormedXmlIssue(xml, { namespaces: "require-bound-prefixes" }) === null
  )
    return xml;
  const token = new RegExp(XML_TOKEN.source, "gu");
  let root = token.exec(xml);
  while (root?.[0].startsWith("<?") || root?.[0].startsWith("<!"))
    root = token.exec(xml);
  const rootName =
    root === null ? undefined : /^<([^\s/>]+)/u.exec(root[0])?.[1];
  if (root === null || rootName === undefined)
    return panic(`${partPath} was patched without a root element`);
  const placement = createKeptRootPlacement(rootName);
  const written = writtenPrefixBindings(model, partPath);
  for (const prefix of missing) {
    const binding = written.get(prefix);
    if (binding === undefined) continue;
    placement.bindings.set(prefix, binding.uri);
    if (binding.ignorable) placement.ignorable.add(prefix);
  }
  const splices = keptRootSplices({
    sourceXml: xml,
    rootStart: root.index,
    placement,
  });
  // With no compatibility prefix free the part stays unbound, and the save's
  // output check refuses it.
  if (splices === null) return xml;
  return (
    spliceXml(xml, splices) ??
    panic(`${partPath} root bindings overlap another splice`)
  );
};

type PlaceOnRootOptions = {
  placement: FragmentPlacement;
  destination: ReplayDestination;
  prefix: string;
  uri: string | undefined;
};

/** Namespaces of the fixed table: their URIs are bounded in length. */
const TABLE_NAMESPACE_URIS: ReadonlySet<string> = new Set(
  Object.values(OOXML_NAMESPACES).map(({ uri }) => uri),
);

/**
 * Whether the declaration of `prefix` goes on the kept root: its namespace is
 * outside the fixed table, so its URI can be any length and repeating it on
 * every fragment would grow the part by that length per fragment. A table
 * namespace stays on the fragment, where its bounded URI keeps an untouched
 * root byte for byte.
 *
 * The part writer avoids conflicting root and body bindings. A model handed to
 * the save without an op may still spell a prefix the destination binds to
 * another namespace: no root declaration can rebind it, so that fragment
 * declares it itself, at the cost of the URI once per such fragment.
 */
const placeOnRoot = ({
  placement,
  destination,
  prefix,
  uri,
}: PlaceOnRootOptions): boolean => {
  if (
    placement.type === "fragment" ||
    uri === undefined ||
    prefix === "" ||
    TABLE_NAMESPACE_URIS.has(uri)
  )
    return false;
  const bound =
    destination.bindings.get(prefix) ?? placement.bindings.get(prefix);
  if (bound !== undefined && bound !== uri) return false;
  placement.bindings.set(prefix, uri);
  return true;
};

/** The {@link ReplayDestination} of the content of `element`. */
export const replayDestinationOf = (
  ...elements: readonly XmlElement[]
): ReplayDestination => {
  const markupCompatibilityUri =
    "http://schemas.openxmlformats.org/markup-compatibility/2006";
  const ignorableUris = new Set<string>();
  for (const element of elements) {
    const value = getAttributeByNamespaceUri(
      element,
      new Set([markupCompatibilityUri]),
      "Ignorable",
    );
    const scope = effectiveBindings(element);
    for (const prefix of replayIgnorablePrefixes(value ?? "")) {
      const uri = scope.get(prefix);
      if (uri !== undefined) ignorableUris.add(uri);
    }
  }
  const innermost = elements.at(-1);
  return {
    bindings:
      innermost === undefined ? new Map() : effectiveBindings(innermost),
    ignorableUris,
  };
};

// A partial part can supply the compatibility list for destination-bound
// fragments. It cannot supply declarations contributed by omitted siblings.
type GeneratedRoot = XmlElement | { compactIgnorable: string | null };

const inheritedIgnorableOf = (root: XmlElement) =>
  getAttributeByNamespaceUri(
    root,
    new Set([MARKUP_COMPATIBILITY_URI]),
    "Ignorable",
  );

type MaterializeReplayFragmentOptions = {
  xml: string;
  element: XmlElement;
  sourceNamespace: string;
  generatedRoot?: GeneratedRoot;
  validation?: ReplayFragmentValidation | undefined;
  /**
   * Where the fragment goes. A declaration the destination already makes, or
   * one for a prefix the fragment does not use, is left off it.
   */
  target?: ReplayTarget | undefined;
};

/** Where a fragment goes, and where the declarations its destination lacks go. */
export type ReplayTarget = {
  readonly destination: ReplayDestination;
  readonly placement: FragmentPlacement;
};

const validationToken = Symbol("replay-fragment-validation");
export type ReplayFragmentValidation = { readonly [validationToken]: true };
type ReplayFragmentOpening = {
  completeRoot: boolean;
  suffix: string;
  ignorableAttribute: string | undefined;
  escapedIgnorable: string;
  compact: ReturnType<typeof prepareCompactReplaySuffix>;
  /** The declarations `suffix` adds, one by one. */
  bindings: readonly { prefix: string; uri: string }[];
  /** The ignorable prefixes `suffix` adds an attribute for, if it adds one. */
  addedIgnorable: readonly string[] | undefined;
  /** Every prefix the bound fragment ignores, its own and the ones it inherits. */
  ignorable: readonly string[];
  /** The fragment's in-scope bindings once bound. */
  scope: ReadonlyMap<string, string>;
};
type ReplayFragmentState = {
  readonly valid: Set<string>;
  opening?: {
    scope: XmlNamespaceScope | undefined;
    root: GeneratedRoot | undefined;
    plan: ReplayFragmentOpening;
  };
};
const fragmentStates = new WeakMap<
  ReplayFragmentValidation,
  ReplayFragmentState
>();

/**
 * Whether a fragment names `prefix`: in an element or attribute name, a
 * qualified value, or a list of prefixes such as `mc:Ignorable` or
 * `mc:Choice/@Requires`. An overestimate, never an underestimate.
 */
const usesPrefix = (xml: string, prefix: string): boolean => {
  const escaped = prefix.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
  return new RegExp(`(?:^|[<\\s"'/])${escaped}(?=[:\\s"'])`, "u").test(xml);
};

type NeedsIgnorableOptions = {
  xml: string;
  plan: ReplayFragmentOpening;
  destination: ReplayDestination;
  prefix: string;
};

/** Whether the fragment ignores `prefix` where its destination does not. */
const needsIgnorable = ({
  xml,
  plan,
  destination,
  prefix,
}: NeedsIgnorableOptions): boolean => {
  if (!usesPrefix(xml, prefix)) return false;
  const uri = plan.scope.get(prefix);
  return uri === undefined || !destination.ignorableUris.has(uri);
};

/**
 * The suffix the fragment needs where it goes: the declarations and ignorable
 * prefixes it uses that the destination does not already make.
 */
type DestinationSuffixOptions = {
  xml: string;
  plan: ReplayFragmentOpening;
  destination: ReplayDestination;
  placement: FragmentPlacement;
};

const destinationSuffix = ({
  xml,
  plan,
  destination,
  placement,
}: DestinationSuffixOptions): string => {
  const ignorable =
    plan.addedIgnorable?.filter((prefix) =>
      needsIgnorable({ xml, plan, destination, prefix }),
    ) ?? [];
  const compatibilityPrefix = plan.ignorableAttribute?.slice(
    0,
    plan.ignorableAttribute.indexOf(":"),
  );
  const isCompatibility = (prefix: string): boolean =>
    prefix !== "" && prefix === compatibilityPrefix;
  // What the fragment uses and its destination lacks goes on the kept root
  // when the destination binds the prefix to nothing, else on the fragment.
  const onRoot = new Set<string>();
  for (const { prefix, uri } of plan.bindings) {
    if (destination.bindings.get(prefix) === uri || isCompatibility(prefix))
      continue;
    if (
      prefix !== "" &&
      !usesPrefix(xml, prefix) &&
      !ignorable.includes(prefix)
    )
      continue;
    if (placeOnRoot({ placement, destination, prefix, uri }))
      onRoot.add(prefix);
  }
  const fragmentIgnorable: string[] = [];
  for (const prefix of ignorable) {
    if (onRoot.has(prefix) && placement.type === "root")
      placement.ignorable.add(prefix);
    else fragmentIgnorable.push(prefix);
  }
  const keepsIgnorable =
    plan.ignorableAttribute !== undefined && fragmentIgnorable.length > 0;
  const additions: string[] = [];
  if (keepsIgnorable)
    additions.push(
      ` ${plan.ignorableAttribute}="${escapeXmlAttribute(fragmentIgnorable.join(" "))}"`,
    );
  for (const { prefix, uri } of plan.bindings) {
    if (destination.bindings.get(prefix) === uri || onRoot.has(prefix))
      continue;
    const needed = isCompatibility(prefix)
      ? keepsIgnorable || usesPrefix(xml, prefix)
      : prefix === "" ||
        usesPrefix(xml, prefix) ||
        fragmentIgnorable.includes(prefix);
    if (!needed) continue;
    if (
      isCompatibility(prefix) &&
      placeOnRoot({ placement, destination, prefix, uri })
    )
      continue;
    const name = prefix === "" ? "xmlns" : `xmlns:${prefix}`;
    additions.push(` ${name}="${escapeXmlAttribute(uri)}"`);
  }
  return additions.join("");
};

type BindFragmentOpeningOptions = {
  xml: string;
  opening: string;
  plan: ReplayFragmentOpening;
  strict: boolean;
  state: ReplayFragmentState | undefined;
  target: ReplayTarget | undefined;
};
const bindFragmentOpening = ({
  xml,
  opening,
  plan,
  strict,
  state,
  target,
}: BindFragmentOpeningOptions): string | null => {
  const { ignorableAttribute, escapedIgnorable, compact } = plan;
  const suffix = compact?.serialized ?? plan.suffix;
  // The raw fragment may be supplied separately from its parsed source scope.
  const replacedOpening =
    ignorableAttribute !== undefined && opening.includes(ignorableAttribute)
      ? opening.replace(
          XML_ATTRIBUTE,
          (match, name: string, assignment: string, quote: string) =>
            name === ignorableAttribute
              ? `${name}${assignment}${quote}${escapedIgnorable}${quote}`
              : match,
        )
      : opening;
  const close = opening.endsWith("/>")
    ? replacedOpening.length - 2
    : replacedOpening.length - 1;
  const materialized =
    replacedOpening.slice(0, close) +
    suffix +
    replacedOpening.slice(close) +
    xml.slice(opening.length);
  const valid = state?.valid;
  if (valid?.has(materialized) !== true) {
    const compactSafe =
      !strict &&
      compact !== undefined &&
      replacedOpening === opening &&
      isSafeCompactReplayFragment({ xml, suffix: compact });
    if (!compactSafe && !isSafeCapturedXmlDocument(materialized)) return null;
    valid?.add(materialized);
  }
  // The fragment, valid with every declaration, takes only those its
  // destination lacks: it reads the same there, written as an author would.
  if (!strict && target !== undefined) {
    const { destination, placement } = target;
    const needed = plan.ignorable.filter((prefix) =>
      needsIgnorable({ xml, plan, destination, prefix }),
    );
    const ownOpening =
      replacedOpening === opening || needed.length === 0
        ? opening
        : opening.replace(
            XML_ATTRIBUTE,
            (match, name: string, assignment: string, quote: string) =>
              name === ignorableAttribute
                ? `${name}${assignment}${quote}${escapeXmlAttribute(needed.join(" "))}${quote}`
                : match,
          );
    const ownClose = opening.endsWith("/>")
      ? ownOpening.length - 2
      : ownOpening.length - 1;
    return (
      ownOpening.slice(0, ownClose) +
      destinationSuffix({ xml, plan, destination, placement }) +
      ownOpening.slice(ownClose) +
      xml.slice(opening.length)
    );
  }
  // A standalone fragment (including metadata) and every Strict capture
  // consume the full suffix. Ask the caller to retry with the complete part.
  if (!plan.completeRoot) return null;
  if (!strict) return materialized;
  const parsed = parseStreamingXml(materialized);
  if (parsed.status !== "parsed") return null;
  const root = getChildElements(parsed.value).at(0);
  return root === undefined
    ? null
    : captureSourceProfileXml(root, DOCX_CONFORMANCE_CLASSES.STRICT);
};

/** Validation shared by both replay passes of a single save. */
export const createReplayFragmentValidation = (): ReplayFragmentValidation => {
  const token = Object.freeze({ [validationToken]: true } as const);
  fragmentStates.set(token, { valid: new Set() });
  return token;
};

/** Keep the authored order of markup compatibility prefixes. */
export const replayIgnorablePrefixes = (value: string): string[] => [
  ...new Set(value.trim().split(/\s+/u).filter(Boolean)),
];

/** Bind a replay fragment once, retaining existing local declarations and compatibility tokens. */
export const materializeReplayFragment = ({
  xml,
  element,
  sourceNamespace,
  generatedRoot,
  validation,
  target,
}: MaterializeReplayFragmentOptions): string | null => {
  const strict = TRANSITIONAL_NAMESPACE_BY_STRICT_URI.has(sourceNamespace);
  const first = XML_TOKEN.exec(xml);
  if (
    !first ||
    first.index !== 0 ||
    first[0].startsWith("<!") ||
    first[0].startsWith("<?")
  )
    return null;
  const opening = first[0];
  const state =
    validation === undefined ? undefined : fragmentStates.get(validation);
  const sibling =
    state === undefined || hasReplayOpeningDeclarations(element)
      ? undefined
      : state;
  const scope = element.namespaceScope;
  const cached = sibling?.opening;
  if (
    cached !== undefined &&
    cached.scope === scope &&
    cached.root === generatedRoot
  )
    return bindFragmentOpening({
      xml,
      opening,
      plan: cached.plan,
      strict,
      state,
      target,
    });
  const additions = [];
  const bindings = effectiveBindings(element);
  const markupCompatibilityUri =
    "http://schemas.openxmlformats.org/markup-compatibility/2006";
  const ignorableUris = new Set([markupCompatibilityUri]);
  const partial =
    generatedRoot !== undefined && "compactIgnorable" in generatedRoot;
  const inheritedIgnorable = partial
    ? generatedRoot.compactIgnorable
    : generatedRoot && inheritedIgnorableOf(generatedRoot);
  const localIgnorable = getAttributeByNamespaceUri(
    element,
    ignorableUris,
    "Ignorable",
  );
  const ignorable = replayIgnorablePrefixes(
    `${inheritedIgnorable ?? ""} ${localIgnorable ?? ""}`,
  );
  let ignorableAttribute: string | undefined;
  let escapedIgnorable = "";
  let addedIgnorable: readonly string[] | undefined;
  if (ignorable.length > 0) {
    const localAttribute = Object.keys(element.attributes ?? {}).find(
      (name) => {
        const colon = name.indexOf(":");
        return (
          colon > 0 &&
          getLocalName(name) === "Ignorable" &&
          bindings.get(name.slice(0, colon)) === markupCompatibilityUri
        );
      },
    );
    const compatibilityPrefix =
      localAttribute?.slice(0, localAttribute.indexOf(":")) ??
      [...bindings].find(
        ([prefix, uri]) => prefix !== "" && uri === markupCompatibilityUri,
      )?.[0];
    if (
      compatibilityPrefix === undefined ||
      ignorable.some((prefix) => !bindings.has(prefix))
    )
      return null;
    ignorableAttribute = `${compatibilityPrefix}:Ignorable`;
    escapedIgnorable = escapeXmlAttribute(ignorable.join(" "));
    if (localIgnorable === null) {
      additions.push(` ${ignorableAttribute}="${escapedIgnorable}"`);
      addedIgnorable = ignorable;
    }
  }
  const added: { prefix: string; uri: string }[] = [];
  for (const [prefix, uri] of bindings) {
    const name = prefix === "" ? "xmlns" : `xmlns:${prefix}`;
    if (element.attributes?.[name] !== undefined) continue;
    additions.push(` ${name}="${escapeXmlAttribute(uri)}"`);
    added.push({ prefix, uri });
  }
  const suffix = additions.join("");
  const plan = {
    completeRoot: !partial,
    suffix,
    ignorableAttribute,
    escapedIgnorable,
    bindings: added,
    addedIgnorable,
    ignorable,
    scope: bindings,
    compact:
      sibling !== undefined && !strict
        ? prepareCompactReplaySuffix(suffix)
        : undefined,
  };
  if (sibling !== undefined)
    sibling.opening = { scope, root: generatedRoot, plan };
  return bindFragmentOpening({
    xml,
    opening,
    plan,
    strict,
    state,
    target,
  });
};

const paragraphIdentity = (value: BlockContent): string | undefined =>
  value.type === "paragraph" ? value.paraId?.toUpperCase() : undefined;

type CandidateQueue = { indices: number[]; cursor: number };
type AddCandidateOptions = {
  map: Map<string, CandidateQueue>;
  key: string;
  index: number;
};
const addCandidate = ({ map, key, index }: AddCandidateOptions): void => {
  const queue = map.get(key);
  if (queue) queue.indices.push(index);
  else map.set(key, { indices: [index], cursor: 0 });
};
const takeCandidate = (
  queue: CandidateQueue | undefined,
  used: ReadonlySet<number>,
): number | undefined => {
  if (!queue) return undefined;
  while (queue.cursor < queue.indices.length) {
    const candidate = queue.indices[queue.cursor];
    queue.cursor += 1;
    if (candidate !== undefined && !used.has(candidate)) return candidate;
  }
  return undefined;
};

type ReplayScopeOptions = {
  source: XmlNamespaceScope | undefined;
  generated: XmlNamespaceScope | undefined;
  generatedRoot: GeneratedRoot | undefined;
};

type StoryBlockReplayOptions = {
  sourceXml: string;
  baselineContent: readonly BlockContent[];
  currentContent: readonly BlockContent[];
  serializedXml: string;
  ignoredChild?: string;
};

/**
 * A source story whose blocks each match their baseline model block, as a
 * replay reads it: block ranges in source order. Only
 * container blocks keep their element, for a nested replay; a source read once
 * serves every later save of the same part without holding its tree.
 */
type SourceStory = {
  readonly rootName: string | undefined;
  readonly namespace: string;
  readonly range: XmlRange;
  readonly blocks: readonly {
    readonly start: number;
    readonly end: number;
    readonly element: XmlElement | undefined;
  }[];
  /** Start of the ignored child, where blocks enter a story that has none. */
  readonly ignoredStart: number | undefined;
};

const isContainerBlock = (block: BlockContent | undefined): boolean =>
  block?.type === "table" ||
  block?.type === "blockSdt" ||
  block?.type === "blockCustomXml";

const readSourceStory = (
  story: ReadStory,
  baselineContent: readonly BlockContent[],
  ignoredChild: string | undefined,
): SourceStory | null => {
  if (
    story.blocks.length !== baselineContent.length ||
    story.blocks.some(
      (block, index) =>
        !modelMatchesElement({
          value: baselineContent[index],
          element: block.element,
          mode: "source",
        }),
    )
  )
    return null;
  const ignored =
    ignoredChild === undefined
      ? undefined
      : getChildElements(story.root).find(
          (child) =>
            getLocalName(child.name) === ignoredChild &&
            WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(child) ?? ""),
        );
  return {
    rootName: story.root.name,
    namespace: getNamespaceUri(story.root) ?? "",
    range: story.range,
    blocks: story.blocks.map(({ element, start, end }, index) => ({
      start,
      end,
      element: isContainerBlock(baselineContent[index]) ? element : undefined,
    })),
    ignoredStart: ignored && getXmlSourceRange(ignored)?.start,
  };
};

// Complete part replay also distinguishes property order. Individual blocks
// follow savedFingerprint, which ignores order and computed list markers.
const sameValue = (
  left: unknown,
  right: unknown,
  mode: "body" | "block",
): boolean => {
  if (left === right) return true;
  if (
    left === null ||
    right === null ||
    typeof left !== "object" ||
    typeof right !== "object"
  )
    return false;
  if (Array.isArray(left))
    return (
      Array.isArray(right) &&
      left.length === right.length &&
      left.every((item, index) => sameValue(item, right[index], mode))
    );
  if (Array.isArray(right)) return false;
  const keys = (value: object) => {
    const paragraph =
      mode === "block" && "type" in value && value.type === "paragraph";
    return Object.keys(value).filter(
      (key) =>
        !(paragraph && key === "listRendering") &&
        Reflect.get(value, key) !== undefined,
    );
  };
  const a = keys(left);
  const b = keys(right);
  return (
    a.length === b.length &&
    a.every(
      (key, index) =>
        (mode === "body" ? b[index] === key : Object.hasOwn(right, key)) &&
        sameValue(Reflect.get(left, key), Reflect.get(right, key), mode),
    )
  );
};

export const sameDocumentBody = (
  current: DocumentBody,
  baseline: DocumentBody,
) => sameValue(current, baseline, "body");

type BlockMatch = { originalIndex: number | undefined; unchanged: boolean };
type BlockPlan = {
  matches: BlockMatch[];
  partial?: { generated: number[]; blocks: BlockContent[] };
};

const matchBlocks = (
  baselineContent: readonly BlockContent[],
  currentContent: readonly BlockContent[],
): BlockMatch[] => {
  const identities = new Map<string, CandidateQueue>();
  const byFingerprint = new Map<string, CandidateQueue>();
  for (const [index, block] of baselineContent.entries()) {
    const identity = paragraphIdentity(block);
    if (identity !== undefined)
      addCandidate({ map: identities, key: identity, index });
  }
  const used = new Set<number>();
  let cursor = 0;
  // Extend the queue only as far as the first available equal candidate.
  const byValue = (block: BlockContent) => {
    const key = savedFingerprint(block);
    const queued = takeCandidate(byFingerprint.get(key), used);
    if (queued !== undefined) return queued;
    while (cursor < baselineContent.length) {
      const index = cursor++;
      if (used.has(index)) continue;
      const fingerprint = savedFingerprint(baselineContent[index]);
      if (key === fingerprint) return index;
      addCandidate({ map: byFingerprint, key: fingerprint, index });
    }
    return undefined;
  };
  return currentContent.map((block, index) => {
    const identity = paragraphIdentity(block);
    let originalIndex =
      takeCandidate(
        identity === undefined ? undefined : identities.get(identity),
        used,
      ) ?? byValue(block);
    if (
      originalIndex === undefined &&
      isContainerBlock(block) &&
      !used.has(index) &&
      baselineContent[index]?.type === block.type
    )
      originalIndex = index;
    if (originalIndex !== undefined) used.add(originalIndex);
    return {
      originalIndex,
      unchanged:
        originalIndex !== undefined &&
        sameValue(block, baselineContent[originalIndex], "block"),
    };
  });
};

type PlanDocumentBlocksOptions = {
  sourceXml: string;
  baseline: DocumentBody;
  current: DocumentBody;
  written: DocumentBody;
  requiresGeneration: (block: BlockContent) => boolean;
};

// Avoid a speculative write when we already know a consumer needs the
// complete root. Other replacements, including nested ones, bind only the
// prefixes used at their destination. bindFragmentOpening enforces this too.
export const planDocumentBlocks = ({
  sourceXml,
  baseline,
  current,
  written,
  requiresGeneration,
}: PlanDocumentBlocksOptions): BlockPlan | null => {
  const source = readSourceDocument(sourceXml, baseline);
  if (
    !source ||
    TRANSITIONAL_NAMESPACE_BY_STRICT_URI.has(source.story.namespace) ||
    canonicalJson(baseline.background) !== canonicalJson(current.background) ||
    canonicalJson(baseline.finalSectionProperties) !==
      canonicalJson(current.finalSectionProperties)
  )
    return null;
  const matches = matchBlocks(baseline.content, current.content);
  const generated: number[] = [];
  const blocks: BlockContent[] = [];
  for (const [index, match] of matches.entries()) {
    const block = written.content[index];
    if (!block) return { matches };
    if (!match.unchanged || requiresGeneration(block)) {
      generated.push(index);
      blocks.push(block);
    }
  }
  return generated.length < current.content.length
    ? { matches, partial: { generated, blocks } }
    : { matches };
};

type StoryReplayOptions = {
  plan?: BlockPlan | undefined;
  /** The XML the source story's offsets index. */
  sourceXml: string;
  /** The XML the generated story's offsets index. */
  serializedXml: string;
  source: SourceStory;
  generated: ReadStory;
  baselineContent: readonly BlockContent[];
  currentContent: readonly BlockContent[];
  generatedRoot: GeneratedRoot;
  validation?: ReplayFragmentValidation | undefined;
  /** What the source story declares where its blocks go. */
  destination: ReplayDestination;
  /** Where the declarations the destination lacks go, once per replay. */
  placement: KeptRootPlacement;
};

/**
 * Replace only mapped block ranges, retaining authored root syntax and every
 * intervening gap. The splices are in the source story's offsets.
 */
const replayStoryBlocks = ({
  plan,
  sourceXml,
  serializedXml,
  source,
  generated,
  baselineContent,
  currentContent,
  generatedRoot,
  validation,
  destination,
  placement,
}: StoryReplayOptions): XmlSplice[] | null => {
  if (
    getLocalName(source.rootName) !== getLocalName(generated.root.name) ||
    generated.blocks.length !==
      (plan?.partial?.generated.length ?? currentContent.length) ||
    generated.blocks.some(
      (block, index) =>
        !modelMatchesElement({
          value: currentContent[plan?.partial?.generated[index] ?? index],
          element: block.element,
          mode: "generated",
        }),
    )
  )
    return null;
  const matches = plan?.matches ?? matchBlocks(baselineContent, currentContent);
  const fragments: string[] = [];
  let generatedIndex = 0;
  for (const [index, block] of currentContent.entries()) {
    const match = matches[index];
    if (!match) return null;
    const { originalIndex, unchanged } = match;
    const original =
      originalIndex === undefined ? undefined : source.blocks[originalIndex];
    const replacement =
      plan?.partial === undefined ||
      plan.partial.generated[generatedIndex] === index
        ? generated.blocks[generatedIndex++]
        : undefined;
    if (original && unchanged) {
      fragments.push(sourceXml.slice(original.start, original.end));
      continue;
    }
    if (!replacement) return null;
    if (original && originalIndex !== undefined && original.element) {
      const nested = replayNestedBlock({
        sourceXml,
        serializedXml,
        sourceElement: original.element,
        generatedElement: replacement.element,
        baseline: baselineContent[originalIndex],
        current: block,
        generatedRoot,
      });
      if (nested !== null) {
        fragments.push(nested);
        continue;
      }
    }
    const fragment = materializeReplayFragment({
      xml: serializedXml.slice(replacement.start, replacement.end),
      element: replacement.element,
      sourceNamespace: source.namespace,
      generatedRoot,
      validation,
      target: { destination, placement },
    });
    if (fragment === null) return null;
    fragments.push(fragment);
  }
  const splices: XmlSplice[] = source.blocks.map((block, index) => ({
    start: block.start,
    end: block.end,
    newXml:
      index === source.blocks.length - 1
        ? fragments.slice(index).join("")
        : (fragments[index] ?? ""),
  }));
  if (source.blocks.length === 0 && fragments.length > 0) {
    const opening = XML_TOKEN.exec(
      sourceXml.slice(source.range.start, source.range.end),
    )?.[0];
    if (!opening || !source.rootName) return null;
    if (opening.endsWith("/>")) {
      splices.push({
        start: source.range.start,
        end: source.range.end,
        newXml: `${opening.slice(0, -2)}>${fragments.join("")}</${source.rootName}>`,
      });
    } else {
      // The story's own closing tag: the last one that starts inside it.
      const close =
        source.ignoredStart ??
        sourceXml.lastIndexOf("</", source.range.end - 1);
      if (close < source.range.start) return null;
      splices.push({ start: close, end: close, newXml: fragments.join("") });
    }
  }
  return splices;
};

/** Read both stories from their own XML and replay them in one pass. */
const replayBlocks = (
  {
    sourceXml,
    baselineContent,
    currentContent,
    serializedXml,
    ignoredChild,
  }: StoryBlockReplayOptions,
  scope?: ReplayScopeOptions,
): string | null => {
  const sourceStory = readStory(sourceXml, scope?.source, ignoredChild);
  const generated = readStory(serializedXml, scope?.generated, ignoredChild);
  const source =
    sourceStory && readSourceStory(sourceStory, baselineContent, ignoredChild);
  if (!source || !generated) return null;
  const placement = createKeptRootPlacement(sourceStory.root.name ?? "");
  const splices = replayStoryBlocks({
    sourceXml,
    serializedXml,
    source,
    generated,
    baselineContent,
    currentContent,
    generatedRoot: scope?.generatedRoot ?? generated.root,
    destination: replayDestinationOf(sourceStory.root),
    placement,
  });
  const rootStart = getXmlSourceRange(sourceStory.root)?.start;
  if (splices === null || rootStart === undefined) return null;
  const rootSplices = keptRootSplices({ sourceXml, rootStart, placement });
  return rootSplices === null
    ? null
    : spliceXml(sourceXml, [...rootSplices, ...splices]);
};

export const buildStoryBlockReplay = (
  options: StoryBlockReplayOptions,
): string | null => replayBlocks(options);

const withoutChildren = (value: object, key: string) =>
  Object.fromEntries(Object.entries(value).filter(([name]) => name !== key));
const wordChildren = (element: XmlElement, name: string) =>
  getChildElements(element).filter(
    (child) =>
      getLocalName(child.name) === name &&
      WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(child) ?? ""),
  );

type NestedBlockOptions = {
  sourceXml: string;
  serializedXml: string;
  sourceElement: XmlElement;
  generatedElement: XmlElement;
  baseline: BlockContent | undefined;
  current: BlockContent;
  generatedRoot: GeneratedRoot;
};
const replayNestedBlock = ({
  sourceXml,
  serializedXml,
  sourceElement,
  generatedElement,
  baseline,
  current,
  generatedRoot,
}: NestedBlockOptions): string | null => {
  if (baseline === undefined || baseline.type !== current.type) return null;
  const sourceRange = getXmlSourceRange(sourceElement);
  if (!sourceRange) return null;
  const splices: XmlSplice[] = [];
  const nestedContent = (
    sourceContainer: XmlElement,
    generatedContainer: XmlElement,
    before: readonly BlockContent[],
    after: readonly BlockContent[],
  ) => {
    const sourceContentRange = getXmlSourceRange(sourceContainer);
    const generatedContentRange = getXmlSourceRange(generatedContainer);
    if (!sourceContentRange || !generatedContentRange) return false;
    const patched = replayBlocks(
      {
        sourceXml: sourceXml.slice(
          sourceContentRange.start,
          sourceContentRange.end,
        ),
        serializedXml: serializedXml.slice(
          generatedContentRange.start,
          generatedContentRange.end,
        ),
        baselineContent: before,
        currentContent: after,
      },
      {
        source: sourceContainer.namespaceScope,
        generated: generatedContainer.namespaceScope,
        generatedRoot,
      },
    );
    if (patched === null) return false;
    splices.push({
      start: sourceContentRange.start - sourceRange.start,
      end: sourceContentRange.end - sourceRange.start,
      newXml: patched,
    });
    return true;
  };
  switch (current.type) {
    case "blockSdt":
    case "blockCustomXml": {
      if (
        (baseline.type !== "blockSdt" && baseline.type !== "blockCustomXml") ||
        canonicalJson(withoutChildren(baseline, "content")) !==
          canonicalJson(withoutChildren(current, "content"))
      )
        return null;
      if (current.type === "blockCustomXml") {
        if (
          !nestedContent(
            sourceElement,
            generatedElement,
            baseline.content,
            current.content,
          )
        )
          return null;
        break;
      }
      const sourceChildren = wordChildren(sourceElement, "sdtContent");
      const generatedChildren = wordChildren(generatedElement, "sdtContent");
      const sourceContainer = sourceChildren.at(0);
      const generatedContainer = generatedChildren.at(0);
      if (
        sourceChildren.length !== 1 ||
        generatedChildren.length !== 1 ||
        !sourceContainer ||
        !generatedContainer ||
        !nestedContent(
          sourceContainer,
          generatedContainer,
          baseline.content,
          current.content,
        )
      )
        return null;
      break;
    }
    case "table": {
      if (
        baseline.type !== "table" ||
        baseline.rows.length !== current.rows.length ||
        canonicalJson(withoutChildren(baseline, "rows")) !==
          canonicalJson(withoutChildren(current, "rows"))
      )
        return null;
      const sourceRows = wordChildren(sourceElement, "tr");
      const generatedRows = wordChildren(generatedElement, "tr");
      if (
        sourceRows.length !== current.rows.length ||
        generatedRows.length !== current.rows.length
      )
        return null;
      for (const [rowIndex, row] of current.rows.entries()) {
        const beforeRow = baseline.rows[rowIndex];
        const sourceRow = sourceRows[rowIndex];
        const generatedRow = generatedRows[rowIndex];
        if (
          beforeRow === undefined ||
          beforeRow.cells.length !== row.cells.length ||
          canonicalJson(withoutChildren(beforeRow, "cells")) !==
            canonicalJson(withoutChildren(row, "cells")) ||
          !sourceRow ||
          !generatedRow
        )
          return null;
        const sourceCells = wordChildren(sourceRow, "tc");
        const generatedCells = wordChildren(generatedRow, "tc");
        if (
          sourceCells.length !== row.cells.length ||
          generatedCells.length !== row.cells.length
        )
          return null;
        for (const [cellIndex, cell] of row.cells.entries()) {
          const beforeCell = beforeRow.cells[cellIndex];
          const sourceCell = sourceCells[cellIndex];
          const generatedCell = generatedCells[cellIndex];
          if (
            beforeCell === undefined ||
            canonicalJson(withoutChildren(beforeCell, "content")) !==
              canonicalJson(withoutChildren(cell, "content")) ||
            !sourceCell ||
            !generatedCell
          )
            return null;
          // tcPr is wrapper metadata; retain it outside the content region.
          if (
            !replayCellContent({
              sourceXml,
              serializedXml,
              sourceCell,
              generatedCell,
              before: beforeCell.content,
              after: cell.content,
              sourceRangeStart: sourceRange.start,
              splices,
              generatedRoot,
            })
          )
            return null;
        }
      }
      break;
    }
    case "paragraph":
    case "preservedBlock":
    case "bookmarkStart":
    case "bookmarkEnd":
    case "commentRangeStart":
    case "commentRangeEnd":
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
      return null;
    default: {
      const unreachable: never = current;
      return unreachable;
    }
  }
  return spliceXml(
    sourceXml.slice(sourceRange.start, sourceRange.end),
    splices,
  );
};

type CellContentOptions = {
  sourceXml: string;
  serializedXml: string;
  sourceCell: XmlElement;
  generatedCell: XmlElement;
  before: readonly BlockContent[];
  after: readonly BlockContent[];
  sourceRangeStart: number;
  splices: XmlSplice[];
  generatedRoot: GeneratedRoot;
};
const replayCellContent = ({
  sourceXml,
  serializedXml,
  sourceCell,
  generatedCell,
  before,
  after,
  sourceRangeStart,
  splices,
  generatedRoot,
}: CellContentOptions): boolean => {
  const sourceRange = getXmlSourceRange(sourceCell);
  const generatedRange = getXmlSourceRange(generatedCell);
  if (!sourceRange || !generatedRange) return false;
  const sourceProperties = wordChildren(sourceCell, "tcPr");
  const generatedProperties = wordChildren(generatedCell, "tcPr");
  if (sourceProperties.length > 1 || generatedProperties.length > 1)
    return false;
  const sourceProperty = sourceProperties.at(0);
  const generatedProperty = generatedProperties.at(0);
  const sourceView = sourceXml.slice(sourceRange.start, sourceRange.end);
  let generatedView = serializedXml.slice(
    generatedRange.start,
    generatedRange.end,
  );
  const baselineContent = [...before];
  const currentContent: BlockContent[] = [...after];
  if (sourceProperty !== undefined) {
    if (
      getChildElements(sourceCell).at(0) !== sourceProperty ||
      !generatedProperty ||
      getChildElements(generatedCell).at(0) !== generatedProperty
    )
      return false;
    const range = getXmlSourceRange(sourceProperty);
    if (!range) return false;
    const propertyXml = materializeReplayFragment({
      xml: sourceXml.slice(range.start, range.end),
      element: sourceProperty,
      sourceNamespace: getNamespaceUri(sourceCell) ?? "",
    });
    if (propertyXml === null) return false;
    // Wrapper metadata is unchanged. Treat it as an explicitly owned opaque
    // child so source offsets, lexical syntax and surrounding gaps stay exact.
    const property = {
      type: "preservedBlock",
      xml: propertyXml,
    } as const satisfies BlockContent;
    baselineContent.unshift(property);
    currentContent.unshift(property);
  } else if (generatedProperty !== undefined) {
    const range = getXmlSourceRange(generatedProperty);
    if (!range) return false;
    const stripped = spliceXml(generatedView, [
      {
        start: range.start - generatedRange.start,
        end: range.end - generatedRange.start,
        newXml: "",
      },
    ]);
    if (stripped === null) return false;
    generatedView = stripped;
  }
  const patched = replayBlocks(
    {
      sourceXml: sourceView,
      serializedXml: generatedView,
      baselineContent,
      currentContent,
    },
    {
      source: sourceCell.namespaceScope,
      generated: generatedCell.namespaceScope,
      generatedRoot,
    },
  );
  if (patched === null) return false;
  splices.push({
    start: sourceRange.start - sourceRangeStart,
    end: sourceRange.end - sourceRangeStart,
    newXml: patched,
  });
  return true;
};

const readDocumentStory = (xml: string) => {
  const document = readStory(xml);
  if (!document || getLocalName(document.root.name) !== "document") return null;
  const bodies = wordChildren(document.root, "body");
  const body = bodies.at(0);
  if (
    bodies.length !== 1 ||
    !body ||
    wordChildren(body, "sectPr").length > 1 ||
    wordChildren(document.root, "background").length > 1
  )
    return null;
  const range = getXmlSourceRange(body);
  return range ? { document, body, range } : null;
};

/** The trusted source part as every save of it reads it. */
type SourceDocument = {
  readonly bodyRange: XmlRange;
  readonly bodyScope: XmlNamespaceScope | undefined;
  readonly story: SourceStory;
  readonly destination: ReplayDestination;
  /** Where the part's root start tag begins, for declarations a replay adds. */
  readonly rootStart: number;
  readonly rootName: string;
};

// A source part is read once per captured baseline (null: it cannot be read or
// does not match the baseline). The key is the private captured body, whose
// fingerprint getDocumentSourceBaseline verifies before a save passes it here,
// so neither the part nor its baseline can have changed since.
const sourceDocuments = new WeakMap<
  DocumentBody,
  { readonly xml: string; readonly read: SourceDocument | null }
>();

const readSourceDocument = (
  sourceXml: string,
  baseline: DocumentBody,
): SourceDocument | null => {
  const cached = sourceDocuments.get(baseline);
  if (cached?.xml === sourceXml) return cached.read;
  const source = readDocumentStory(sourceXml);
  const body = source && storyOfElement(source.body, "sectPr");
  const story = body && readSourceStory(body, baseline.content, "sectPr");
  const rootStart = source
    ? getXmlSourceRange(source.document.root)?.start
    : undefined;
  const read =
    source && story && rootStart !== undefined
      ? {
          bodyRange: source.range,
          bodyScope: source.body.namespaceScope,
          story,
          destination: replayDestinationOf(source.document.root, source.body),
          rootStart,
          rootName: source.document.root.name ?? "",
        }
      : null;
  sourceDocuments.set(baseline, { xml: sourceXml, read });
  return read;
};

/** Validate source/model correspondence before replaying an unchanged complete part. */
export const canReplayDocumentSource = (
  sourceXml: string,
  baseline: DocumentBody,
): boolean => readSourceDocument(sourceXml, baseline) !== null;

type DocumentBlockReplayOptions = {
  plan?: BlockPlan | undefined;
  sourceXml: string;
  serializedXml: string;
  baseline: DocumentBody;
  current: DocumentBody;
  validation?: ReplayFragmentValidation | undefined;
};

/**
 * Replay body blocks and modeled document metadata inside the authored part
 * shell. The generated part is read once; the source part once per baseline.
 *
 * The answer carries the replayed body blocks when those are all it changed.
 * It carries none when the replay also rewrote the section properties, the
 * background or a self-closing body, which are not children of the body.
 */
export const buildDocumentBlockReplay = ({
  plan,
  sourceXml,
  serializedXml,
  baseline,
  current,
  validation,
}: DocumentBlockReplayOptions): SerializedPart | null => {
  const source = readSourceDocument(sourceXml, baseline);
  const generatedStory = readDocumentStory(serializedXml);
  if (!source || !generatedStory) return null;
  const { bodyRange: sourceRange, bodyScope: sourceBodyScope } = source;
  const { document: generated, body: generatedBody } = generatedStory;
  const generatedBlocks = storyOfElement(generatedBody, "sectPr");
  if (!generatedBlocks) return null;
  const generatedRoot =
    plan?.partial === undefined
      ? generated.root
      : { compactIgnorable: inheritedIgnorableOf(generated.root) };
  const placement = createKeptRootPlacement(source.rootName);
  const bodySplices = replayStoryBlocks({
    plan,
    sourceXml,
    serializedXml,
    source: source.story,
    generated: generatedBlocks,
    baselineContent: baseline.content,
    currentContent: current.content,
    generatedRoot,
    validation,
    destination: source.destination,
    placement,
  });
  if (bodySplices === null) return null;
  const rootSplices = keptRootSplices({
    sourceXml,
    rootStart: source.rootStart,
    placement,
  });
  if (rootSplices === null) return null;
  // The splices that change the source; the others copy a block's own bytes.
  const replayed = [
    ...rootSplices,
    ...bodySplices.filter(
      ({ start, end, newXml }) => newXml !== sourceXml.slice(start, end),
    ),
  ];
  let blocksOnly = replayed.every(
    ({ start, end }) => start !== sourceRange.start || end !== sourceRange.end,
  );
  let bodyXml = spliceXml(
    sourceXml.slice(sourceRange.start, sourceRange.end),
    bodySplices.map(({ start, end, newXml }) => ({
      start: start - sourceRange.start,
      end: end - sourceRange.start,
      newXml,
    })),
  );
  if (bodyXml === null) return null;
  const replaceMetadata = (
    xml: string,
    sourceContainer: XmlElement,
    generatedContainer: XmlElement,
    name: string,
  ): string | null => {
    const before = wordChildren(sourceContainer, name);
    const after = wordChildren(generatedContainer, name);
    if (before.length > 1 || after.length > 1) return null;
    const old = before.at(0);
    const next = after.at(0);
    const containerRange = getXmlSourceRange(sourceContainer);
    const oldRange = old && getXmlSourceRange(old);
    const nextRange = next && getXmlSourceRange(next);
    if (!containerRange || (old && !oldRange) || (next && !nextRange))
      return null;
    const replacement =
      next && nextRange
        ? materializeReplayFragment({
            xml: serializedXml.slice(nextRange.start, nextRange.end),
            element: next,
            sourceNamespace: getNamespaceUri(sourceContainer) ?? "",
            generatedRoot,
          })
        : "";
    if (replacement === null) return null;
    if (oldRange)
      return spliceXml(xml, [
        {
          start: oldRange.start - containerRange.start,
          end: oldRange.end - containerRange.start,
          newXml: replacement,
        },
      ]);
    if (!next) return xml;
    const insertion =
      name === "background"
        ? (XML_TOKEN.exec(xml)?.[0].length ?? -1)
        : xml.lastIndexOf("</");
    if (insertion < 0) return null;
    return spliceXml(xml, [
      { start: insertion, end: insertion, newXml: replacement },
    ]);
  };
  if (
    canonicalJson(baseline.finalSectionProperties) !==
    canonicalJson(current.finalSectionProperties)
  ) {
    const reparsed = parseStreamingXmlWithSourceRanges(
      bodyXml,
      sourceBodyScope,
    );
    if (reparsed.status !== "parsed") return null;
    const root = getChildElements(reparsed.value).at(0);
    if (!root) return null;
    bodyXml = replaceMetadata(bodyXml, root, generatedBody, "sectPr");
    if (bodyXml === null) return null;
    blocksOnly = false;
  }
  let result = spliceXml(sourceXml, [
    ...rootSplices,
    { start: sourceRange.start, end: sourceRange.end, newXml: bodyXml },
  ]);
  if (result === null) return null;
  if (
    canonicalJson(baseline.background) !== canonicalJson(current.background)
  ) {
    const reparsed = readStory(result);
    if (!reparsed) return null;
    // Root range can begin after an XML declaration: keep those absolute offsets.
    const rootXml = result.slice(reparsed.range.start, reparsed.range.end);
    const replaced = replaceMetadata(
      rootXml,
      reparsed.root,
      generated.root,
      "background",
    );
    if (replaced === null) return null;
    result = spliceXml(result, [
      {
        start: reparsed.range.start,
        end: reparsed.range.end,
        newXml: replaced,
      },
    ]);
    if (result === null) return null;
    blocksOnly = false;
  }
  return {
    xml: result,
    replay: blocksOnly ? { source: sourceXml, splices: replayed } : undefined,
  };
};
