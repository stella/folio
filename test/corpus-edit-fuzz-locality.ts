/**
 * Which package parts an edit may touch.
 *
 * An edit may write the part it asks for (a comment, a list, a style the
 * document lacks) and what announces a new part. Any other part must keep the
 * bytes a save without the edit gives it.
 */

import { onlyBoundValueChanged } from "./consumer-scenarios/support/bound-text";
import type { Operation } from "./consumer-scenarios/support/operations";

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
        onlyGainsStyle(left, right, styleId))
    ) {
      continue;
    }
    changed.push(name);
  }
  return changed.toSorted();
};
