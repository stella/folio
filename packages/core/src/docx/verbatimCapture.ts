const UntranslatableStrictNamespaceErrorBase: TaggedErrorClass<"UntranslatableStrictNamespaceError"> =
  TaggedError("UntranslatableStrictNamespaceError");

/**
 * The one way to turn parsed markup into a string a rebuilt part replays.
 *
 * folio parses Strict and Transitional packages and rebuilds every package as
 * Transitional. Modeled properties are re-serialized, so they come out
 * Transitional whatever the source was; content the parser keeps verbatim —
 * raw property XML, drawing and shape bodies, text-box markup, unmodeled
 * extensions — does not, and a Strict fragment copied under a Transitional root
 * changes meaning: the namespaces it declares stay Strict while the root is
 * not, and its values are spelled the way Strict spells them (`155.85pt`,
 * `20%`) where the Transitional attribute is a number.
 *
 * A fragment is therefore converted here, at capture, where its own namespace
 * scope still says which conformance class produced it. Nothing downstream has
 * to know: {@link captureVerbatimXml} is the only producer of replayed markup,
 * and a fragment that carries no Strict namespace passes through byte for byte.
 */

import { panic, TaggedError, type TaggedErrorClass } from "better-result";

import { DOCX_CONFORMANCE_CLASSES } from "@stll/docx-core/model";
import { readXml } from "@stll/docx-core/xml";
import {
  assertXmlResourceLimits,
  FOLIO_XML_RESOURCE_LIMITS,
} from "@stll/docx-core/xml/limits";
import { attachXmlNamespaceContext } from "@stll/docx-core/xml/namespaces";

import type { DocxConformanceClass } from "../types/document";
import { encodeUtf8 } from "../utils/textEncoding";
import { directionalStyleName } from "./strictNames";
import {
  type SlotEncoding,
  TRANSITIONAL_NAMESPACE_BY_STRICT_URI,
} from "./strictValueEncodings.gen";
import {
  isStrictNamespaceUri,
  NUMBERS_PER_PERCENT,
  percentageSpelling,
  STRICT_URI_PREFIX,
  toTransitionalNamespaceUri,
  transitionalSlotEncoding,
} from "./transitionalSpelling";
import { roundHalfAwayFromZero, universalMeasureAs } from "./universalMeasure";
import {
  chargeCopiedNamespaceDeclarations,
  cloneElement,
  elementToXml,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespacePrefix,
  NAMESPACES,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  resolveAttributeNamespaceUri,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
  type XmlNamespaceScope,
} from "./xmlParser";
import { getDocxXmlLexicalIssue, getDocxXmlSafetyIssue } from "./xmlSafety";

/** A Strict fragment uses a namespace that has no Transitional counterpart. */
export class UntranslatableStrictNamespaceError extends UntranslatableStrictNamespaceErrorBase<{
  message: string;
  uri: string;
}> {}

const TRANSITIONAL_URIS: ReadonlySet<string> = new Set(
  TRANSITIONAL_NAMESPACE_BY_STRICT_URI.values(),
);
const XML_NAMESPACE_URI = "http://www.w3.org/XML/1998/namespace";
const XMLNS_NAMESPACE_URI = "http://www.w3.org/2000/xmlns/";
const XSI_NAMESPACE_URI = "http://www.w3.org/2001/XMLSchema-instance";
const NCNAME = /^[\p{L}_][\p{L}\p{N}._\-\u00b7\p{M}]*$/u;
const MC_QNAME_LIST_ATTRIBUTES = new Set([
  "PreserveAttributes",
  "PreserveElements",
  "ProcessContent",
]);

type NamespaceValueKind = "prefix-list" | "qname" | "qname-list";

/**
 * Drawing extensions the repository has no schema for.
 *
 * `wp14:pctWidth` and its siblings are Microsoft vocabularies, but they are
 * DrawingML by construction and DrawingML has one integer encoding for a
 * percentage, so a Strict producer's `20%` there converts like `a:alpha`'s.
 * Lengths are left alone: only an attribute's own type says what unit its
 * number counts, and guessing one would corrupt the value silently.
 */
const DRAWING_EXTENSION_MARKERS: readonly string[] = [
  "/wordprocessingCanvas",
  "/wordprocessingDrawing",
  "/wordprocessingGroup",
  "/wordprocessingInk",
  "/wordprocessingShape",
];

const isUnschemadDrawingNamespace = (uri: string): boolean =>
  !TRANSITIONAL_URIS.has(uri) &&
  DRAWING_EXTENSION_MARKERS.some((marker) => uri.includes(marker));

/** The Transitional spelling of one Strict-produced value, or the value unchanged. */
const transitionalValue = (
  value: string,
  namespaceUri: string,
  encoding: SlotEncoding | undefined,
): string => {
  const measureUnit = encoding?.measure;
  if (measureUnit !== undefined) {
    const measure = universalMeasureAs(value, measureUnit);
    if (measure !== undefined) {
      return String(measure);
    }
  }

  const percentage = percentageSpelling(value);
  if (percentage === undefined) {
    return value;
  }
  const percentUnit =
    encoding?.percent ??
    (isUnschemadDrawingNamespace(namespaceUri)
      ? "thousandthPercent"
      : undefined);
  if (percentUnit === undefined) {
    return value;
  }
  return String(
    roundHalfAwayFromZero(percentage * NUMBERS_PER_PERCENT[percentUnit]),
  );
};

/**
 * Which conformance class produced a subtree's markup.
 *
 * Inherited rather than read per element: an extension such as
 * `wp14:sizeRelH` has one namespace in both classes, so only its OOXML
 * ancestry says how its producer spelled the values inside it.
 */
type FragmentOrigin = "strict" | "transitional";

const originOf = (
  element: XmlElement,
  inherited: FragmentOrigin,
): FragmentOrigin => {
  const uri = element.namespaceUri;
  if (uri === undefined) {
    return inherited;
  }
  if (isStrictNamespaceUri(uri)) {
    return "strict";
  }
  if (uri.startsWith(STRICT_URI_PREFIX)) {
    throw new UntranslatableStrictNamespaceError({
      message: `Strict namespace ${uri} has no Transitional counterpart; folio will not replay it under a Transitional root.`,
      uri,
    });
  }
  return TRANSITIONAL_URIS.has(uri) ? "transitional" : inherited;
};

/** A same-local-name extension attribute is not a slot in the element's vocabulary. */
const attributeSlotEncoding = (
  element: XmlElement,
  name: string,
): SlotEncoding | undefined => {
  if (getNamespacePrefix(name) !== null) {
    const attributeUri = resolveAttributeNamespaceUri(element, name);
    if (
      attributeUri === undefined ||
      element.namespaceUri === undefined ||
      toTransitionalNamespaceUri(attributeUri) !==
        toTransitionalNamespaceUri(element.namespaceUri)
    )
      return undefined;
  }
  return transitionalSlotEncoding(
    element.namespaceUri,
    getLocalName(element.name),
    getLocalName(name),
  );
};

const convertAttributes = (
  element: XmlElement,
  namespaceUri: string,
  convertValues: boolean,
): Record<string, string | number | undefined> | undefined => {
  const attributes = element.attributes ?? {};
  let converted: Record<string, string | number | undefined> | undefined;
  for (const [name, raw] of Object.entries(attributes)) {
    if (typeof raw !== "string") {
      continue;
    }
    let next = raw;
    if (name === "xmlns" || name.startsWith("xmlns:")) {
      next = toTransitionalNamespaceUri(raw);
    } else if (convertValues) {
      next = transitionalValue(
        raw,
        namespaceUri,
        attributeSlotEncoding(element, name),
      );
    }
    if (next === raw) {
      continue;
    }
    converted ??= { ...attributes };
    converted[name] = next;
  }
  return converted;
};

const childWithValue = (child: XmlElement, text: string): XmlElement =>
  text === child.text ? child : { ...child, text };

const toTransitional = (
  element: XmlElement,
  inherited: FragmentOrigin,
): XmlElement => {
  if (element.type === "text") {
    return element;
  }

  const origin = originOf(element, inherited);
  const namespaceUri =
    element.namespaceUri === undefined
      ? ""
      : toTransitionalNamespaceUri(element.namespaceUri);
  const localName = getLocalName(element.name);
  const textEncoding = transitionalSlotEncoding(
    element.namespaceUri,
    localName,
  );

  const attributes = element.attributes
    ? convertAttributes(element, namespaceUri, origin === "strict")
    : undefined;

  let elements: XmlElement[] | undefined;
  for (const [index, child] of (element.elements ?? []).entries()) {
    const next =
      origin === "strict" &&
      child.type === "text" &&
      typeof child.text === "string"
        ? childWithValue(
            child,
            transitionalValue(child.text, namespaceUri, textEncoding),
          )
        : toTransitional(child, origin);
    if (next === child) {
      continue;
    }
    elements ??= [...(element.elements ?? [])];
    elements[index] = next;
  }

  if (attributes === undefined && elements === undefined) {
    return element;
  }
  return {
    ...element,
    ...(attributes === undefined ? {} : { attributes }),
    ...(elements === undefined ? {} : { elements }),
  };
};

/** True when any binding in scope, including inherited ones, is a Strict namespace. */
const scopeDeclaresStrict = (scope: XmlNamespaceScope | undefined): boolean => {
  for (let current = scope; current; current = current.parent) {
    for (const uri of current.bindings.values()) {
      if (uri.startsWith(STRICT_URI_PREFIX)) {
        return true;
      }
    }
  }
  return false;
};

const resolveNamespaceBinding = (
  scope: XmlNamespaceScope | undefined,
  prefix: string,
): string | undefined => {
  if (prefix === "xml") {
    return XML_NAMESPACE_URI;
  }
  for (let current = scope; current; current = current.parent) {
    const value = current.bindings.get(prefix);
    if (value !== undefined) {
      return value;
    }
  }
  return undefined;
};

const namespaceValueKind = (
  element: XmlElement,
  attributeName: string,
): NamespaceValueKind | null => {
  const prefix = getNamespacePrefix(attributeName);
  const namespaceUri =
    prefix === null
      ? ""
      : toTransitionalNamespaceUri(
          resolveNamespaceBinding(element.namespaceScope, prefix) ?? "",
        );
  const localName = getLocalName(attributeName);
  if (namespaceUri === XSI_NAMESPACE_URI && localName === "type") {
    return "qname";
  }
  if (namespaceUri === NAMESPACES.mc) {
    if (localName === "Ignorable" || localName === "MustUnderstand") {
      return "prefix-list";
    }
    if (MC_QNAME_LIST_ATTRIBUTES.has(localName)) {
      return "qname-list";
    }
  }
  if (
    prefix === null &&
    localName === "Requires" &&
    getLocalName(element.name ?? "") === "Choice" &&
    toTransitionalNamespaceUri(element.namespaceUri ?? "") === NAMESPACES.mc
  ) {
    return "prefix-list";
  }
  return null;
};

const referencedNamespacePrefixes = (
  element: XmlElement,
  attributeName: string,
  value: string,
): readonly string[] | null => {
  const kind = namespaceValueKind(element, attributeName);
  if (kind === null) {
    return [];
  }
  const tokens = value.trim() === "" ? [] : value.trim().split(/\s+/u);
  if (kind === "qname" && tokens.length !== 1) {
    return null;
  }
  const prefixes: string[] = [];
  for (const token of tokens) {
    if (kind === "prefix-list") {
      if (
        !NCNAME.test(token) ||
        resolveNamespaceBinding(element.namespaceScope, token) === undefined
      ) {
        return null;
      }
      prefixes.push(token);
      continue;
    }
    const parts = token.split(":");
    if (parts.length > 2 || parts.some((part) => !NCNAME.test(part))) {
      return null;
    }
    const prefix = parts.length === 2 ? parts[0]! : "";
    if (
      prefix !== "" &&
      resolveNamespaceBinding(element.namespaceScope, prefix) === undefined
    ) {
      return null;
    }
    prefixes.push(prefix);
  }
  return prefixes;
};

/** The declarations markup inherits and uses, which a capture adds to it. */
export const inheritedNamespaceDeclarations = (
  element: XmlElement,
): Record<string, string> => {
  const additions: Record<string, string> = {};
  const rootAttributes = element.attributes ?? {};

  const addInheritedBinding = (node: XmlElement, prefix: string): void => {
    if (prefix === "xml" || prefix === "xmlns") {
      return;
    }
    const attributeName = prefix === "" ? "xmlns" : `xmlns:${prefix}`;
    if (
      rootAttributes[attributeName] !== undefined ||
      additions[attributeName] !== undefined
    ) {
      return;
    }
    const namespaceUri = resolveNamespaceBinding(node.namespaceScope, prefix);
    if (namespaceUri === undefined) {
      return;
    }
    const canonicalNamespace = OOXML_NAMESPACE_SCOPE.bindings.get(prefix);
    if (
      canonicalNamespace !== undefined &&
      toTransitionalNamespaceUri(namespaceUri) === canonicalNamespace
    ) {
      return;
    }
    additions[attributeName] = namespaceUri;
  };

  const visit = (
    node: XmlElement,
    inheritedDeclarations: ReadonlySet<string>,
  ): void => {
    const declarations = new Set(inheritedDeclarations);
    for (const name of Object.keys(node.attributes ?? {})) {
      if (name === "xmlns") {
        declarations.add("");
      } else if (name.startsWith("xmlns:")) {
        declarations.add(name.slice("xmlns:".length));
      }
    }

    const elementPrefix = node.name ? getNamespacePrefix(node.name) : null;
    if (elementPrefix !== null && !declarations.has(elementPrefix)) {
      addInheritedBinding(node, elementPrefix);
    } else if (elementPrefix === null && !declarations.has("")) {
      addInheritedBinding(node, "");
    }

    for (const [name, value] of Object.entries(node.attributes ?? {})) {
      if (name === "xmlns" || name.startsWith("xmlns:")) {
        continue;
      }
      const attributePrefix = getNamespacePrefix(name);
      if (attributePrefix !== null && !declarations.has(attributePrefix)) {
        addInheritedBinding(node, attributePrefix);
      }
      const prefixes = referencedNamespacePrefixes(node, name, String(value));
      if (prefixes === null) {
        continue;
      }
      for (const prefix of prefixes) {
        if (!declarations.has(prefix)) {
          addInheritedBinding(node, prefix);
        }
      }
    }

    for (const child of node.elements ?? []) {
      if (child.type === "element") {
        visit(child, declarations);
      }
    }
  };

  visit(element, new Set());
  return additions;
};

/**
 * Serialize parsed markup for replay inside a rebuilt Transitional part.
 *
 * Every verbatim capture goes through here — a lint rule keeps
 * {@link elementToXml} out of reach of the parsers — so a replay path added
 * later cannot skip the conversion. Markup that binds no Strict namespace,
 * anywhere in scope or in the fragment itself, is serialized once and returned
 * unchanged.
 */
const materializeInheritedNamespaceBindings = (
  element: XmlElement,
): XmlElement => {
  const additions = inheritedNamespaceDeclarations(element);
  if (Object.keys(additions).length === 0) return element;
  chargeCopiedNamespaceDeclarations(element, additions);
  return cloneElement(element, {
    attributes: { ...element.attributes, ...additions },
  });
};

/**
 * The local name of a captured fragment's root element.
 *
 * The fragments in the sink are folio's own output — `captureVerbatimXml`
 * serialises one element and materialises its namespace bindings — so the
 * start tag is the first thing in the string and reading its name off the
 * front is exact rather than a guess about arbitrary markup.
 */
export const capturedRootName = (xml: string): string | undefined => {
  const name = /^<([^\s/>]+)/u.exec(xml)?.at(1);
  return name === undefined ? undefined : getLocalName(name);
};

export const captureVerbatimXml = (element: XmlElement): string => {
  const replayableElement = materializeInheritedNamespaceBindings(element);
  const xml = elementToXml(replayableElement);
  if (
    !xml.includes(STRICT_URI_PREFIX) &&
    !scopeDeclaresStrict(replayableElement.namespaceScope)
  ) {
    return xml;
  }
  return elementToXml(toTransitional(replayableElement, "transitional"));
};

type SanitizeCapturedXmlOptions = {
  allowedLocalNames: ReadonlySet<string>;
  allowedNamespaceUris: ReadonlySet<string>;
  inheritedNamespaceScope?: XmlNamespaceScope;
  requiredNamespaceBindings?: ReadonlyMap<string, string>;
  transform?: (element: XmlElement) => XmlElement;
  validate?: (element: XmlElement) => boolean;
};

const hasRequiredNamespaceBindings = (
  element: XmlElement,
  required: ReadonlyMap<string, string> | undefined,
): boolean => {
  if (!required) {
    return true;
  }
  for (const [prefix, namespaceUri] of required) {
    const resolved = resolveNamespaceBinding(element.namespaceScope, prefix);
    if (
      resolved === undefined ||
      toTransitionalNamespaceUri(resolved) !== namespaceUri
    ) {
      return false;
    }
  }
  return true;
};

const validNamespaceDeclaration = (name: string, value: string): boolean => {
  if (name === "xmlns") {
    return value !== XML_NAMESPACE_URI && value !== XMLNS_NAMESPACE_URI;
  }
  const prefix = name.slice("xmlns:".length);
  const normalizedPrefix = prefix.toLowerCase();
  if (normalizedPrefix.startsWith("xml") && prefix !== "xml") {
    return false;
  }
  if (prefix === "xml") {
    return value === XML_NAMESPACE_URI;
  }
  return (
    value !== "" && value !== XML_NAMESPACE_URI && value !== XMLNS_NAMESPACE_URI
  );
};

const hasBoundNamespaces = (root: XmlElement): boolean => {
  const pending = [root];
  while (pending.length > 0) {
    const element = pending.pop();
    if (!element || element.type !== "element" || !element.name) {
      return false;
    }
    const elementPrefix = getNamespacePrefix(element.name);
    if (
      elementPrefix === "xmlns" ||
      (elementPrefix !== null &&
        elementPrefix !== "xml" &&
        resolveNamespaceBinding(element.namespaceScope, elementPrefix) ===
          undefined)
    ) {
      return false;
    }

    const expandedAttributeNames = new Set<string>();
    for (const [name, rawValue] of Object.entries(element.attributes ?? {})) {
      const value = String(rawValue ?? "");
      if (name === "xmlns" || name.startsWith("xmlns:")) {
        if (!validNamespaceDeclaration(name, value)) {
          return false;
        }
        continue;
      }
      const prefix = getNamespacePrefix(name);
      if (
        prefix === "xmlns" ||
        (prefix !== null &&
          prefix !== "xml" &&
          resolveNamespaceBinding(element.namespaceScope, prefix) === undefined)
      ) {
        return false;
      }
      const attributeNamespace =
        prefix === null
          ? ""
          : resolveNamespaceBinding(element.namespaceScope, prefix);
      // Strict and Transitional bindings become the same namespace on replay.
      // Detect the resulting duplicate before conversion so two lexical names
      // cannot collapse into one expanded attribute name.
      const replayNamespace = toTransitionalNamespaceUri(
        attributeNamespace ?? "",
      );
      const expandedName = `${replayNamespace}\u0000${getLocalName(name)}`;
      if (expandedAttributeNames.has(expandedName)) {
        return false;
      }
      expandedAttributeNames.add(expandedName);
      if (referencedNamespacePrefixes(element, name, value) === null) {
        return false;
      }
    }
    for (const child of getChildElements(element)) {
      pending.push(child);
    }
  }
  return true;
};

type ReplayLimits = NonNullable<
  Parameters<typeof assertXmlResourceLimits>[0]["limits"]
>;

type ReadCompactReplayRootOptions = {
  xml: string;
  limits?: ReplayLimits;
  inheritedNamespaceScope?: XmlNamespaceScope;
};
const readCompactReplayRoot = ({
  xml,
  limits,
  inheritedNamespaceScope,
}: ReadCompactReplayRootOptions) => {
  try {
    const resources = assertXmlResourceLimits({
      xml,
      ...(limits === undefined ? {} : { limits }),
    });
    if (getDocxXmlLexicalIssue(xml) !== null) return undefined;
    const parsed = readXml(xml, {
      conformance: "well-formed",
      ...(inheritedNamespaceScope === undefined
        ? {}
        : { inheritedNamespaceScope }),
    });
    if (parsed.status !== "parsed") return undefined;
    const root = getChildElements(parsed.value).at(0);
    return root === undefined ? undefined : { root, resources };
  } catch {
    return undefined;
  }
};

const isNamespaceAttribute = (name: string): boolean =>
  name === "xmlns" || name.startsWith("xmlns:");

export const hasReplayOpeningDeclarations = ({
  attributes,
}: XmlElement): boolean =>
  attributes !== undefined &&
  Object.keys(attributes).some(
    (name) => isNamespaceAttribute(name) || getLocalName(name) === "Ignorable",
  );

const compactSuffixToken = Symbol("compact-replay-suffix");
type ReplaySuffix = {
  readonly [compactSuffixToken]: true;
  readonly serialized: string;
  readonly inherited: XmlNamespaceScope;
  readonly limits: Readonly<ReplayLimits>;
};

/** Prepare the exact namespace and compatibility attributes the replay writer adds. */
export const prepareCompactReplaySuffix = (
  suffix: string,
): ReplaySuffix | undefined => {
  if (
    !suffix.startsWith(" ") ||
    suffix.includes("<") ||
    suffix.includes(">") ||
    suffix.includes("&")
  )
    return undefined;
  const envelope = `<folio-replay-suffix${suffix}/>`;
  const checked = readCompactReplayRoot({ xml: envelope });
  if (checked === undefined || checked.resources.elements !== 1)
    return undefined;
  const { root, resources } = checked;
  if (root.namespaceScope === undefined || !hasBoundNamespaces(root))
    return undefined;
  const compatibility = Object.keys(root.attributes ?? {}).filter(
    (name) => !isNamespaceAttribute(name),
  );
  const ignorable = compatibility.at(0);
  if (
    compatibility.length > 1 ||
    (ignorable !== undefined &&
      (getLocalName(ignorable) !== "Ignorable" ||
        resolveAttributeNamespaceUri(root, ignorable) !== NAMESPACES.mc))
  )
    return undefined;
  return Object.freeze({
    [compactSuffixToken]: true as const,
    serialized: suffix,
    inherited: root.namespaceScope,
    limits: Object.freeze({
      ...FOLIO_XML_RESOURCE_LIMITS,
      maxBytes:
        FOLIO_XML_RESOURCE_LIMITS.maxBytes - encodeUtf8(suffix).byteLength,
      maxAttributesPerPart:
        FOLIO_XML_RESOURCE_LIMITS.maxAttributesPerPart - resources.attributes,
    }),
  });
};

type ReplayInput = {
  xml: string;
  suffix: ReplaySuffix;
};

/** Prove that the compact tree has the same bounds and namespace meaning after binding. */
export const isSafeCompactReplayFragment = ({
  xml,
  suffix,
}: ReplayInput): boolean => {
  if (!xml.startsWith("<") || xml.includes("&") || xml.includes("<?"))
    return false;
  const checked = readCompactReplayRoot({
    xml,
    limits: suffix.limits,
    inheritedNamespaceScope: suffix.inherited,
  });
  if (checked === undefined) return false;
  return (
    checked.resources.maxDepth < FOLIO_XML_RESOURCE_LIMITS.maxDepth &&
    !hasReplayOpeningDeclarations(checked.root) &&
    hasBoundNamespaces(checked.root)
  );
};

const parsedReplayEnvelope = (
  xml: string,
  inheritedNamespaceScope: XmlNamespaceScope,
): XmlElement | null => {
  let wrapper: XmlElement | undefined;
  try {
    wrapper = parseXml(
      `<folio-replay-envelope>${xml}</folio-replay-envelope>`,
      inheritedNamespaceScope,
    ).elements?.at(0);
  } catch {
    return null;
  }
  if (!wrapper || wrapper.type !== "element") {
    return null;
  }
  let root: XmlElement | null = null;
  for (const child of wrapper.elements ?? []) {
    if (child.type === "text") {
      if (String(child.text ?? "").trim() !== "") {
        return null;
      }
      continue;
    }
    if (child.type !== "element" || root !== null) {
      return null;
    }
    root = child;
  }
  return root;
};

const xmlResourceCounts = (xml: string) => {
  try {
    return assertXmlResourceLimits({ xml });
  } catch {
    return undefined;
  }
};

const EMPTY_NAMESPACE_SCOPE: XmlNamespaceScope = { bindings: new Map() };

/** Validate a complete XML part immediately before package output. */
export const isSafeCapturedXmlDocument = (xml: string): boolean => {
  const trimmed = xml.trim();
  if (trimmed === "") return false;
  const resources = xmlResourceCounts(xml);
  if (resources === undefined) return false;
  // The replay envelope occupies one level in the existing reader. An
  // entity-free element can supply both the syntax verdict and the same
  // decoded namespace tree in a single read.
  if (xml.startsWith("<") && !xml.includes("&") && !xml.includes("<?")) {
    if (
      resources.maxDepth >= FOLIO_XML_RESOURCE_LIMITS.maxDepth ||
      getDocxXmlLexicalIssue(xml) !== null
    )
      return false;
    const parsed = readXml(xml, { conformance: "well-formed" });
    const root =
      parsed.status === "parsed"
        ? getChildElements(parsed.value).at(0)
        : undefined;
    return root !== undefined && hasBoundNamespaces(root);
  }
  if (getDocxXmlSafetyIssue(xml) !== null) return false;
  const root = parsedReplayEnvelope(trimmed, EMPTY_NAMESPACE_SCOPE);
  return root !== null && hasBoundNamespaces(root);
};

const captureAllowedElement = (
  element: XmlElement,
  {
    allowedLocalNames,
    allowedNamespaceUris,
    inheritedNamespaceScope,
    requiredNamespaceBindings,
    transform,
    validate,
  }: SanitizeCapturedXmlOptions,
): string | null => {
  let passesDomainValidation = true;
  try {
    passesDomainValidation = validate?.(element) ?? true;
  } catch {
    return null;
  }
  if (
    element.type !== "element" ||
    !element.name ||
    !allowedLocalNames.has(getLocalName(element.name)) ||
    !allowedNamespaceUris.has(
      toTransitionalNamespaceUri(element.namespaceUri ?? ""),
    ) ||
    !hasBoundNamespaces(element) ||
    !hasRequiredNamespaceBindings(element, requiredNamespaceBindings) ||
    !passesDomainValidation
  ) {
    return null;
  }
  try {
    const replayElement = transform?.(element) ?? element;
    const transformedPassesDomainValidation =
      transform === undefined ? true : (validate?.(replayElement) ?? true);
    if (
      !transformedPassesDomainValidation ||
      !hasBoundNamespaces(replayElement) ||
      !hasRequiredNamespaceBindings(replayElement, requiredNamespaceBindings)
    ) {
      return null;
    }
    const captured = captureVerbatimXml(replayElement);
    const capturedRoot = parsedReplayEnvelope(
      captured,
      inheritedNamespaceScope ?? OOXML_NAMESPACE_SCOPE,
    );
    if (
      capturedRoot === null ||
      !hasBoundNamespaces(capturedRoot) ||
      !hasRequiredNamespaceBindings(capturedRoot, requiredNamespaceBindings) ||
      !(validate?.(capturedRoot) ?? true)
    ) {
      return null;
    }
    return captured;
  } catch {
    return null;
  }
};

/**
 * Re-parse and serialize one captured element before replaying it.
 *
 * The parser deliberately ignores declarations, processing instructions,
 * comments, and document types. Returning the caller's source string after a
 * successful parse would therefore replay tokens that were never validated.
 * This function returns only the parsed root serialized through the capture
 * owner, and rejects siblings, unexpected roots, and namespace shadowing.
 */
const sanitizeCapturedXmlElement = (
  xml: string,
  options: SanitizeCapturedXmlOptions,
): string | null => {
  const trimmed = xml.trim();
  if (!trimmed) {
    return null;
  }
  if (
    xmlResourceCounts(xml) === undefined ||
    getDocxXmlSafetyIssue(xml) !== null
  ) {
    return null;
  }

  const root = parsedReplayEnvelope(
    trimmed,
    options.inheritedNamespaceScope ?? OOXML_NAMESPACE_SCOPE,
  );
  return root ? captureAllowedElement(root, options) : null;
};

/**
 * Characters of source and sanitized XML one sanitizer retains. A paragraph
 * capture is a few hundred characters, so this holds every distinct capture of
 * a large document while bounding what outlives the documents it came from.
 */
const CAPTURED_XML_SANITIZER_CACHE_CHARACTERS = 2 * 1024 * 1024;
/**
 * What one cache entry costs beyond its strings, in characters. Charging it
 * keeps many short keys from holding far more memory than their text, and
 * caps the entry count at the budget divided by this.
 */
const CAPTURED_XML_SANITIZER_ENTRY_OVERHEAD_CHARACTERS = 64;

const capturedXmlCacheCharacters = (
  xml: string,
  sanitized: string | null,
): number =>
  CAPTURED_XML_SANITIZER_ENTRY_OVERHEAD_CHARACTERS +
  xml.length +
  (sanitized?.length ?? 0);

/**
 * {@link sanitizeCapturedXmlElement} over fixed options, memoized by source
 * string.
 *
 * Sanitizing is a pure function of the string and the options, and a capture
 * is fixed when it is parsed, so every save after the first would otherwise
 * re-parse and re-validate the same markup. The key is the string rather than
 * the object holding it: editor round-trips copy capture holders, but the
 * string they carry is the one the parser produced. `transform` and `validate`
 * must therefore depend on nothing but the element they are given.
 */
export const createCapturedXmlSanitizer = (
  options: SanitizeCapturedXmlOptions,
): ((xml: string | undefined) => string | null) => {
  const cache = new Map<string, string | null>();
  let cachedCharacters = 0;
  return (xml) => {
    if (xml === undefined) {
      return null;
    }
    const cached = cache.get(xml);
    if (cached !== undefined) {
      return cached;
    }
    const sanitized = sanitizeCapturedXmlElement(xml, options);
    const characters = capturedXmlCacheCharacters(xml, sanitized);
    if (characters > CAPTURED_XML_SANITIZER_CACHE_CHARACTERS) {
      return sanitized;
    }
    for (const [oldestXml, oldestSanitized] of cache) {
      if (
        cachedCharacters + characters <=
        CAPTURED_XML_SANITIZER_CACHE_CHARACTERS
      ) {
        break;
      }
      cache.delete(oldestXml);
      cachedCharacters -= capturedXmlCacheCharacters(
        oldestXml,
        oldestSanitized,
      );
    }
    cache.set(xml, sanitized);
    cachedCharacters += characters;
    return sanitized;
  };
};

const STRICT_BY_TRANSITIONAL = new Map(
  [...TRANSITIONAL_NAMESPACE_BY_STRICT_URI].map(([strict, transitional]) => [
    transitional,
    strict,
  ]),
);

const strictPercentage = (
  value: string,
  unit: keyof typeof NUMBERS_PER_PERCENT,
): string =>
  /^-?\d+(?:\.\d+)?$/u.test(value)
    ? `${Number(value) / NUMBERS_PER_PERCENT[unit]}%`
    : value;

/** Translate generated markup by namespace/slot, never by a user-text replacement. */
const strictElement = (element: XmlElement): void => {
  const localName = getLocalName(element.name);
  for (const [name, value] of Object.entries(element.attributes ?? {})) {
    if (typeof value !== "string") continue;
    if (name === "xmlns" || name.startsWith("xmlns:")) {
      element.attributes![name] = STRICT_BY_TRANSITIONAL.get(value) ?? value;
      continue;
    }
    // Graphic payload URIs name the vocabulary of their children.
    if (
      localName === "graphicData" &&
      toTransitionalNamespaceUri(element.namespaceUri ?? "") === NAMESPACES.a &&
      name === "uri"
    ) {
      element.attributes![name] = STRICT_BY_TRANSITIONAL.get(value) ?? value;
      continue;
    }
    const encoding = attributeSlotEncoding(element, name);
    if (
      encoding?.percent &&
      (!encoding.measure ||
        getAttributeByNamespaceUri(
          element,
          WORDPROCESSINGML_NAMESPACE_URIS,
          "type",
        ) === "pct")
    ) {
      element.attributes![name] = strictPercentage(value, encoding.percent);
    }
  }
  const encoding = transitionalSlotEncoding(element.namespaceUri, localName);
  for (const child of element.elements ?? []) {
    if (child.type === "element") strictElement(child);
    else if (
      child.type === "text" &&
      typeof child.text === "string" &&
      encoding?.percent
    ) {
      child.text = strictPercentage(child.text, encoding.percent);
    }
  }
};

/** Serialize a generated, scope-bound block in the source part's profile. */
const cloneSourceProfileTree = (element: XmlElement): XmlElement =>
  cloneElement(element, {
    ...(element.attributes === undefined
      ? {}
      : { attributes: { ...element.attributes } }),
    ...(element.elements === undefined
      ? {}
      : { elements: element.elements.map(cloneSourceProfileTree) }),
  });

export const captureSourceProfileXml = (
  element: XmlElement,
  conformance: DocxConformanceClass | undefined,
): string => {
  const owned = cloneSourceProfileTree(element);
  if (conformance === DOCX_CONFORMANCE_CLASSES.STRICT) strictElement(owned);
  const xml = elementToXml(owned);
  if (!isSafeCapturedXmlDocument(xml))
    panic("Generated source-profile markup is unsafe.");
  return xml;
};

/** Prepare generated markup for insertion under an existing namespace scope.
 * Never rebind a prefix used by the source's retained attributes or children. */
export const inSourceScope = (generated: XmlElement, target: XmlElement) => {
  const root = cloneSourceProfileTree(generated);
  const strict = isStrictNamespaceUri(target.namespaceUri ?? "");
  if (strict) strictElement(root);
  const visit = (
    node: XmlElement,
    { scope, owner }: { scope: XmlNamespaceScope | undefined; owner: string },
  ): XmlElement => {
    const copy = { ...node };
    const declarations: Record<string, string> = {};
    const bind = ({
      name,
      uri,
      slot,
    }: {
      name: string;
      uri: string | undefined;
      slot: string;
    }) => {
      if (!uri || name === "xmlns" || name.startsWith("xmlns:")) return name;
      const wanted = strict ? (STRICT_BY_TRANSITIONAL.get(uri) ?? uri) : uri;
      let prefix = getNamespacePrefix(name) ?? "";
      const local =
        strict && WORDPROCESSINGML_NAMESPACE_URIS.has(uri)
          ? directionalStyleName(slot, getLocalName(name))
          : getLocalName(name);
      if (resolveNamespaceBinding(scope, prefix) === wanted)
        return prefix ? prefix + ":" + local : local;
      for (let current = scope; current; current = current.parent) {
        for (const [key, value] of current.bindings) {
          if (
            key &&
            value === wanted &&
            resolveNamespaceBinding(scope, key) === wanted
          )
            return key + ":" + local;
        }
      }
      prefix ||= "ns";
      while (
        resolveNamespaceBinding(scope, prefix) !== undefined ||
        (declarations[prefix] !== undefined && declarations[prefix] !== wanted)
      )
        prefix += "_";
      declarations[prefix] = wanted;
      return prefix + ":" + local;
    };
    const localName = getLocalName(node.name);
    if (node.name)
      copy.name = bind({
        name: node.name,
        uri: node.namespaceUri,
        slot: owner,
      });
    const attrs = Object.entries(node.attributes ?? {}).map(
      ([name, value]) =>
        [
          bind({
            name,
            uri: resolveAttributeNamespaceUri(node, name),
            slot: localName === "ind" ? localName : "",
          }),
          value,
        ] as const,
    );
    copy.attributes = Object.fromEntries(attrs);
    for (const [prefix, value] of Object.entries(declarations))
      copy.attributes["xmlns:" + prefix] = value;
    const local = attachXmlNamespaceContext(copy, scope);
    if (node.elements)
      copy.elements = node.elements.map((child) =>
        child.type === "element"
          ? visit(child, { scope: local, owner: localName })
          : child,
      );
    return copy;
  };
  return visit(root, {
    scope: target.namespaceScope,
    owner: getLocalName(target.name),
  });
};

/** Existing names stay in their own part, even if a source prefix was never
 * declared. The package writer checks the assembled part after binding additions. */
export const captureInPlaceXml = (element: XmlElement) => elementToXml(element);
