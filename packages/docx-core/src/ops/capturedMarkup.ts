import { isPreservedAnnotationMarker } from "../xml/preservedAnnotationMarkers";
import { readXml } from "../xml/streamingXmlParser";
/** Which captured markup a tracked insertion or deletion can hold. */
import type { XmlElement } from "../xml/xmlElement";
import { OOXML_NAMESPACE_SCOPE, OOXML_NS } from "../xml/xmlNamespaceContext";
import { childNodes, type InlineNode } from "./leaves";
import { WRAP_KINDS, type WrapKind } from "./review";

/** The local name of a WordprocessingML element, else `undefined`. */
const wordprocessingName = (element: XmlElement): string | undefined =>
  element.name !== undefined &&
  (element.namespaceUri === OOXML_NS.w ||
    element.namespaceUri === "http://purl.oclc.org/ooxml/wordprocessingml/main")
    ? element.name.slice(element.name.indexOf(":") + 1)
    : undefined;

const holdsElement = (
  element: XmlElement,
  names: ReadonlySet<string>,
): boolean => {
  const name = wordprocessingName(element);
  return (
    (name !== undefined && names.has(name)) ||
    (element.elements ?? []).some((child) => holdsElement(child, names))
  );
};

const LIVE_TEXT: ReadonlySet<string> = new Set(["t", "instrText"]);
/** A record goes inside these where they stand, which captured bytes cannot show. */
const LIFTED: ReadonlySet<string> = new Set(["hyperlink", "fldSimple"]);
const PARAGRAPH: ReadonlySet<string> = new Set(["p"]);
/** Marks and data a simple field's capture may be when a record takes the field apart. */
const FIELD_MARK = /^(?:\w+(?:Start|End)|fldData)$/u;

const rootOf = (xml: string): XmlElement | undefined => {
  const parsed = readXml(xml, {
    conformance: "ooxml",
    inheritedNamespaceScope: OOXML_NAMESPACE_SCOPE,
  });
  if (parsed.status !== "parsed") return undefined;
  const [root, ...rest] = parsed.value.elements ?? [];
  return rest.length === 0 ? root : undefined;
};

/** Whether a capture is a run whose text a save spells as its record asks. */
const isPlainRun = (xml: string): boolean =>
  /^<w:r[\s>]/u.test(xml) &&
  !/<(?:[\w.-]+:)?(?:drawing|pict|object|AlternateContent)\b/u.test(xml);

type RecordCapturesOptions = {
  nodes: readonly InlineNode[];
  kind: WrapKind;
  /** Whether the nodes are a simple field's, whose children a record takes apart. */
  inSimpleField?: boolean;
};

/**
 * Whether a record of the kind can hold every capture in the nodes. A mark
 * showing nothing and a run always go in. Captured content keeps its bytes,
 * so a deletion cannot hold live text in it, except a run's own, and neither
 * kind can hold a captured link or field. A field counts as one unit
 * elsewhere, but a record writes its content out, captures included.
 */
export const recordHoldsCaptures = ({
  nodes,
  kind,
  inSimpleField = false,
}: RecordCapturesOptions): boolean =>
  nodes.every((node) => {
    if (node.type === "preservedInline") {
      if (isPreservedAnnotationMarker(node) || isPlainRun(node.xml))
        return true;
      const root = rootOf(node.xml);
      if (root === undefined || holdsElement(root, LIFTED)) return false;
      if (inSimpleField && !FIELD_MARK.test(wordprocessingName(root) ?? ""))
        return false;
      return kind === WRAP_KINDS.INSERTION || !holdsElement(root, LIVE_TEXT);
    }
    if (node.type === "preservedXml") {
      // A paragraph in a run, as a text box holds, has its own records.
      if (kind === WRAP_KINDS.INSERTION || !/[:<]p[\s>]/u.test(node.xml))
        return true;
      const root = rootOf(node.xml);
      return root !== undefined && !holdsElement(root, PARAGRAPH);
    }
    const field = node.type === "simpleField";
    return recordHoldsCaptures({
      nodes: field ? node.content : (childNodes(node) ?? []),
      kind,
      inSimpleField: field,
    });
  });
