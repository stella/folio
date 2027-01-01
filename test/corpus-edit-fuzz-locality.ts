/**
 * Which package parts an edit may touch.
 *
 * An edit may write the part it asks for (a comment, a list, a style the
 * document lacks) and what announces a new part. Any other part must keep the
 * bytes a save without the edit gives it.
 */

import { onlyBoundValueChanged } from "./consumer-scenarios/support/bound-text";
import type { Operation } from "./consumer-scenarios/support/operations";
import {
  isW,
  parseXml,
  wAttr,
  type XmlNode,
} from "./consumer-scenarios/support/structure-signature";

type Parts = ReadonlyMap<string, Uint8Array>;

const STYLES_PART = "word/styles.xml";
const NUMBERING_PART = "word/numbering.xml";
/** Written with a part the package did not hold. */
const PART_ANNOUNCEMENTS = [
  "word/_rels/document.xml.rels",
  "[Content_Types].xml",
];

const mergedPropertiesOf = (operation: Operation): object => {
  const merged = operation["mergedParagraphProperties"];
  return typeof merged === "object" && merged !== null ? merged : {};
};

const requestsNumbering = (operation: Operation): boolean => {
  const merged = mergedPropertiesOf(operation);
  return (
    Boolean(operation["numbering"]) ||
    ("numbering" in merged && Boolean(merged.numbering))
  );
};

const requestedStyleId = (operation: Operation): string | undefined => {
  const merged = mergedPropertiesOf(operation);
  const styleId =
    operation["styleId"] ?? ("styleId" in merged ? merged.styleId : undefined);
  return typeof styleId === "string" ? styleId : undefined;
};

const sameBytes = (left: Uint8Array, right: Uint8Array): boolean =>
  left.length === right.length &&
  left.every((byte, index) => byte === right[index]);

const STYLE_ELEMENT_RE = /<w:style\b[^>]*>.*?<\/w:style>/gsu;

/** Whether `after` is `before` plus the one definition of `styleId`. */
const onlyGainsStyle = (
  before: Uint8Array,
  after: Uint8Array,
  styleId: string,
): boolean => {
  const decoder = new TextDecoder();
  const text = decoder.decode(after);
  const definitions = [...text.matchAll(STYLE_ELEMENT_RE)].filter(([element]) =>
    element.slice(0, element.indexOf(">")).includes(`w:styleId="${styleId}"`),
  );
  const [added] = definitions;
  if (added === undefined || definitions.length > 1) {
    return false;
  }
  const without =
    text.slice(0, added.index) + text.slice(added.index + added[0].length);
  return without === decoder.decode(before);
};

const allowedParts = (
  operation: Operation,
  before: Parts,
): ReadonlySet<string> => {
  const allowed = new Set(["word/document.xml", "docProps/core.xml"]);
  const allow = (parts: readonly string[]): void => {
    for (const part of parts) {
      allowed.add(part);
    }
  };
  if (operation.type === "commentOnRange") {
    allow([
      "word/comments.xml",
      "word/commentsExtended.xml",
      ...PART_ANNOUNCEMENTS,
    ]);
  }
  if (requestsNumbering(operation)) {
    allow([NUMBERING_PART, ...PART_ANNOUNCEMENTS]);
  }
  if (requestedStyleId(operation) !== undefined && !before.has(STYLES_PART)) {
    allow([STYLES_PART, ...PART_ANNOUNCEMENTS]);
  }
  return allowed;
};

const COMMENT_PART = "word/comments.xml";
const COMMENTS_EXTENDED_PART = "word/commentsExtended.xml";
const FOOTNOTES_PART = "word/footnotes.xml";
const ENDNOTES_PART = "word/endnotes.xml";
const DOCUMENT_PART = "word/document.xml";

const isSessionAttr = (key: string, keepParaId: boolean): boolean => {
  const colon = key.lastIndexOf(":");
  const name = colon >= 0 ? key.slice(colon + 1) : key;
  if (name.startsWith("rsid")) return true;
  if (name === "textId") return true;
  if (!keepParaId && name === "paraId") return true;
  return false;
};

const normalizeW15 = (value: string): string =>
  value.replaceAll(
    "http://schemas.microsoft.com/office/word/2010/11/wordml",
    "http://schemas.microsoft.com/office/word/2012/wordml",
  );

const TEXT_BEARING_TAGS = new Set(["t", "delText", "instrText"]);

const canonicalXmlNode = (node: XmlNode): unknown => {
  const keepParaId = node.tag === "commentEx";
  const keepWhitespace = TEXT_BEARING_TAGS.has(node.tag) && isW(node, node.tag);
  return {
    ns: normalizeW15(node.ns),
    tag: node.tag,
    text: node.text,
    attrs: [...node.attrs]
      .filter(([key]) => !isSessionAttr(key, keepParaId))
      .map(([key, value]): [string, string] => [normalizeW15(key), value])
      .toSorted(([a], [b]) => a.localeCompare(b)),
    kids: node.kids
      .filter(
        (kid) =>
          keepWhitespace || kid.tag !== "#text" || kid.text.trim() !== "",
      )
      .map(canonicalXmlNode),
  };
};

const referencedIdsIn = (
  xml: string,
  refTag: "commentReference" | "footnoteReference" | "endnoteReference",
): Set<string> => {
  const ids = new Set<string>();
  const visit = (node: XmlNode): void => {
    if (isW(node, refTag)) {
      const id = wAttr(node, "id");
      if (id !== undefined) ids.add(id);
    }
    for (const kid of node.kids) visit(kid);
  };
  visit(parseXml(xml));
  return ids;
};

const attrByLocalName = (
  node: XmlNode,
  localName: string,
): string | undefined => {
  for (const [key, value] of node.attrs) {
    const colon = key.lastIndexOf(":");
    const name = colon >= 0 ? key.slice(colon + 1) : key;
    if (name === localName) return value;
  }
  return undefined;
};

const docElement = (xml: string): XmlNode | undefined =>
  parseXml(xml).kids.find((kid) => kid.tag !== "#text");

const removedCommentParaIds = (
  beforeCommentsXml: string,
  removedIds: ReadonlySet<string>,
): Set<string> => {
  const paraIds = new Set<string>();
  const root = docElement(beforeCommentsXml);
  if (!root) return paraIds;
  const collectParaIds = (node: XmlNode): void => {
    if (isW(node, "p")) {
      const paraId = attrByLocalName(node, "paraId");
      if (paraId !== undefined) paraIds.add(paraId.toUpperCase());
    }
    for (const kid of node.kids) collectParaIds(kid);
  };
  for (const kid of root.kids) {
    if (!isW(kid, "comment")) continue;
    const id = wAttr(kid, "id");
    if (id !== undefined && removedIds.has(id)) collectParaIds(kid);
  }
  return paraIds;
};

const sameRemainingEntries = (
  beforeRoot: XmlNode,
  afterRoot: XmlNode,
  shouldDrop: (node: XmlNode) => boolean,
): boolean => {
  const beforeKept = beforeRoot.kids
    .filter((kid) => kid.tag !== "#text" && !shouldDrop(kid))
    .map(canonicalXmlNode);
  const afterKept = afterRoot.kids
    .filter((kid) => kid.tag !== "#text")
    .map(canonicalXmlNode);
  return JSON.stringify(beforeKept) === JSON.stringify(afterKept);
};

const REFERENCE_REMOVING_OPERATIONS = new Set([
  "deleteBlock",
  "replaceBlock",
  "replaceInBlock",
  "replaceRange",
  "deleteTable",
  "deleteTableRow",
  "deleteTableColumn",
  "deleteNote",
]);

/**
 * Whether a note or comment part changed solely by removing entries whose
 * references were removed from `word/document.xml` by an operation that can
 * remove blocks, rows, or words holding a reference, with nothing else altered.
 */
const onlyRemovedUnreferencedEntries = (
  before: Parts,
  after: Parts,
  partName: string,
  operation: Operation,
): boolean => {
  if (!REFERENCE_REMOVING_OPERATIONS.has(operation.type)) return false;
  const beforeDoc = before.get(DOCUMENT_PART);
  const afterDoc = after.get(DOCUMENT_PART);
  const beforePart = before.get(partName);
  const afterPart = after.get(partName);
  if (!beforeDoc || !afterDoc || !beforePart || !afterPart) return false;
  const decoder = new TextDecoder();
  const docBeforeXml = decoder.decode(beforeDoc);
  const docAfterXml = decoder.decode(afterDoc);

  let refTag: "commentReference" | "footnoteReference" | "endnoteReference";
  if (partName === FOOTNOTES_PART) refTag = "footnoteReference";
  else if (partName === ENDNOTES_PART) refTag = "endnoteReference";
  else if (partName === COMMENT_PART || partName === COMMENTS_EXTENDED_PART)
    refTag = "commentReference";
  else return false;

  const beforeIds = referencedIdsIn(docBeforeXml, refTag);
  const afterIds = referencedIdsIn(docAfterXml, refTag);
  const removedIds = new Set([...beforeIds].filter((id) => !afterIds.has(id)));
  if (removedIds.size === 0) return false;

  const beforeRoot = docElement(decoder.decode(beforePart));
  const afterRoot = docElement(decoder.decode(afterPart));
  if (!beforeRoot || !afterRoot) return false;
  if (partName === COMMENTS_EXTENDED_PART) {
    const beforeComments = before.get(COMMENT_PART);
    if (!beforeComments) return false;
    const droppedParaIds = removedCommentParaIds(
      decoder.decode(beforeComments),
      removedIds,
    );
    if (droppedParaIds.size === 0) return false;
    return sameRemainingEntries(beforeRoot, afterRoot, (kid) => {
      const paraId = attrByLocalName(kid, "paraId");
      return paraId !== undefined && droppedParaIds.has(paraId.toUpperCase());
    });
  }

  let entryTag: "comment" | "footnote" | "endnote";
  if (partName === FOOTNOTES_PART) entryTag = "footnote";
  else if (partName === ENDNOTES_PART) entryTag = "endnote";
  else entryTag = "comment";
  return sameRemainingEntries(beforeRoot, afterRoot, (kid) => {
    if (!isW(kid, entryTag)) return false;
    const id = wAttr(kid, "id");
    return id !== undefined && removedIds.has(id);
  });
};

/** The parts an edit changed, added or removed without being asked to. */
export const unrelatedPartChanges = (
  before: Parts,
  after: Parts,
  operation: Operation,
): string[] => {
  const allowed = allowedParts(operation, before);
  const styleId = requestedStyleId(operation);
  const changed: string[] = [];
  for (const name of new Set([...before.keys(), ...after.keys()])) {
    if (allowed.has(name)) {
      continue;
    }
    const left = before.get(name);
    const right = after.get(name);
    if (left === undefined || right === undefined) {
      changed.push(name);
      continue;
    }
    if (
      sameBytes(left, right) ||
      (name.startsWith("customXml/") &&
        onlyBoundValueChanged(before, after, name, operation)) ||
      (name === STYLES_PART &&
        styleId !== undefined &&
        onlyGainsStyle(left, right, styleId)) ||
      onlyRemovedUnreferencedEntries(before, after, name, operation)
    ) {
      continue;
    }
    changed.push(name);
  }
  return changed.toSorted();
};
