import { readXml } from "./streamingXmlParser";
import { OOXML_NAMESPACE_SCOPE, OOXML_NS } from "./xmlNamespaceContext";

const isWordprocessing = (uri: string | undefined): boolean =>
  uri === OOXML_NS.w ||
  uri === "http://purl.oclc.org/ooxml/wordprocessingml/main";

/**
 * Annotation markup written between runs that marks a position and holds
 * nothing: proofing marks (§17.13.8.1), editing permission bounds
 * (§17.13.7.1–2) and custom XML revision range bounds (§17.13.5.4–11).
 */
const ANNOTATION_MARKERS: ReadonlySet<string> = new Set([
  "proofErr",
  "permStart",
  "permEnd",
  "customXmlInsRangeStart",
  "customXmlInsRangeEnd",
  "customXmlDelRangeStart",
  "customXmlDelRangeEnd",
  "customXmlMoveFromRangeStart",
  "customXmlMoveFromRangeEnd",
  "customXmlMoveToRangeStart",
  "customXmlMoveToRangeEnd",
]);

/**
 * Whether a captured paragraph child is a zero-width annotation marker: a
 * position, like a bookmark, and no content a reader placed. A range that
 * covers nothing else covers nothing.
 */
export const isPreservedAnnotationMarker = (marker: {
  readonly xml: string;
  readonly text: string;
  readonly foldedListNumber?: unknown;
}): boolean => {
  if (marker.text !== "" || marker.foldedListNumber !== undefined) return false;
  const parsed = readXml(marker.xml, {
    conformance: "ooxml",
    inheritedNamespaceScope: OOXML_NAMESPACE_SCOPE,
  });
  if (parsed.status !== "parsed") return false;
  const [element, ...rest] = parsed.value.elements ?? [];
  if (
    rest.length > 0 ||
    element?.type !== "element" ||
    element.name === undefined ||
    (element.elements?.length ?? 0) > 0 ||
    !isWordprocessing(element.namespaceUri)
  )
    return false;
  return ANNOTATION_MARKERS.has(
    element.name.slice(element.name.indexOf(":") + 1),
  );
};
