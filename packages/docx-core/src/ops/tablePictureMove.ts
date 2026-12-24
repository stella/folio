import { panic } from "better-result";

import type { DrawingContent, ShapeContent } from "../model/document";
import { MAX_TABLE_PICTURE_ID } from "../model/formatting";
import {
  rewriteStreamingXmlAttributes,
  rewriteStreamingXmlDecimalAttributes,
  scanStreamingXmlElements,
} from "../xml/streamingXmlParser";
import type { XmlElement } from "../xml/xmlElement";
import { OOXML_NS, resolveNamespaceUri } from "../xml/xmlNamespaceContext";

const STRICT_DRAWING = "http://purl.oclc.org/ooxml/drawingml/";

// Captures can omit the namespaces a standard story supplies. Local
// declarations inside the capture still take precedence.
const DRAWING_FRAGMENT_START = `<part xmlns:w="${OOXML_NS.w}" xmlns:wp="${OOXML_NS.wp}" xmlns:pic="${OOXML_NS.pic}" xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:v="${OOXML_NS.v}" xmlns:o="${OOXML_NS.o}">`;
const DRAWING_FRAGMENT_END = "</part>";
const drawingFragment = (xml: string) =>
  `${DRAWING_FRAGMENT_START}${xml}${DRAWING_FRAGMENT_END}`;

const namespaceKind = (uri: string | undefined) => {
  switch (uri) {
    case OOXML_NS.w:
    case "http://purl.oclc.org/ooxml/wordprocessingml/main":
      return "word";
    case OOXML_NS.wp:
    case `${STRICT_DRAWING}wordprocessingDrawing`:
      return "anchor";
    case OOXML_NS.pic:
    case `${STRICT_DRAWING}picture`:
      return "picture";
    case OOXML_NS.a:
    case `${STRICT_DRAWING}main`:
      return "drawing";
    default:
      return undefined;
  }
};

const localName = ({ name }: XmlElement) => name?.slice(name.indexOf(":") + 1);

const PICTURE_ELEMENTS = {
  word: new Set(["drawing"]),
  anchor: new Set([
    "inline",
    "extent",
    "effectExtent",
    "docPr",
    "cNvGraphicFramePr",
  ]),
  picture: new Set(["pic", "nvPicPr", "cNvPr", "cNvPicPr", "blipFill", "spPr"]),
  drawing: new Set([
    "graphic",
    "graphicData",
    "graphicFrameLocks",
    "picLocks",
    "blip",
    "srcRect",
    "stretch",
    "fillRect",
    "xfrm",
    "off",
    "ext",
    "prstGeom",
    "avLst",
    "alphaModFix",
  ]),
};

const numericDrawingId = (value: unknown): number | undefined => {
  if (typeof value !== "string" || !/^[1-9]\d*$/u.test(value)) return undefined;
  const id = Number(value);
  return id <= MAX_TABLE_PICTURE_ID ? id : undefined;
};

const isDocPr = (element: XmlElement) =>
  namespaceKind(element.namespaceUri) === "anchor" &&
  localName(element) === "docPr";

/**
 * What tells one drawing of a package from another: the number DrawingML gives
 * it, and the names VML gives its shape and an embedded object.
 */
export type DrawingIdentities = {
  numbers: Set<number>;
  names: Set<string>;
  /** Every number below it is taken, so a search starts here. */
  nextNumber: number;
  /** Per name without its trailing number, the number a search starts at. */
  nextNames: Map<string, number>;
};

export const noDrawingIdentities = (): DrawingIdentities => ({
  numbers: new Set(),
  names: new Set(),
  nextNumber: 1,
  nextNames: new Map(),
});

/** The VML elements that draw a shape, each under an id of its own. */
const VML_SHAPES = new Set([
  "arc",
  "curve",
  "group",
  "image",
  "line",
  "oval",
  "polyline",
  "rect",
  "roundrect",
  "shape",
]);

/** The attribute of `element` named `local` in the namespace `uri`. */
const qualifiedAttribute = (
  element: XmlElement,
  { uri, local }: { uri: string; local: string },
): string | undefined =>
  Object.keys(element.attributes ?? {}).find((name) => {
    const colon = name.indexOf(":");
    return (
      colon > 0 &&
      name.slice(colon + 1) === local &&
      resolveNamespaceUri(element.namespaceScope, name.slice(0, colon)) === uri
    );
  });

/** The attributes by which `element` names a drawing: its own name, or a reference to one. */
const drawingNameAttributes = (
  element: XmlElement,
): { own: string[]; references: string[] } => {
  const name = localName(element);
  if (element.namespaceUri === OOXML_NS.v && VML_SHAPES.has(name ?? "")) {
    const spid = qualifiedAttribute(element, {
      uri: OOXML_NS.o,
      local: "spid",
    });
    return {
      own: ["id", ...(spid === undefined ? [] : [spid])],
      references: [],
    };
  }
  if (element.namespaceUri === OOXML_NS.o && name === "OLEObject")
    return { own: ["ObjectID"], references: ["ShapeID"] };
  if (namespaceKind(element.namespaceUri) === "word" && name === "control") {
    const shape = qualifiedAttribute(element, {
      uri: element.namespaceUri ?? "",
      local: "shapeid",
    });
    return { own: [], references: shape === undefined ? [] : [shape] };
  }
  return { own: [], references: [] };
};

/** Every authored drawing identity in a captured XML fragment. */
export const readDrawingIdentities = (
  xml: string,
  { numbers, names }: DrawingIdentities,
): void => {
  scanStreamingXmlElements(drawingFragment(xml), ({ element }) => {
    if (isDocPr(element)) {
      const id = numericDrawingId(element.attributes?.["id"]);
      if (id !== undefined) numbers.add(id);
      return;
    }
    for (const attribute of drawingNameAttributes(element).own) {
      const name = element.attributes?.[attribute];
      if (typeof name === "string") names.add(name);
    }
  });
};

/** The lowest drawing number `used` does not hold, added to it. */
export const takeDrawingNumber = (
  used: DrawingIdentities,
): number | undefined => {
  while (used.numbers.has(used.nextNumber)) used.nextNumber += 1;
  const id = used.nextNumber;
  if (id > MAX_TABLE_PICTURE_ID) return undefined;
  used.numbers.add(id);
  return id;
};

/** `name`, its trailing number raised where `used` holds it, added to `used`. */
const takeDrawingName = (name: string, used: DrawingIdentities): string => {
  let next = name;
  if (used.names.has(name)) {
    const digits = /\d{1,15}$/u.exec(name)?.[0] ?? "";
    const stem = name.slice(0, name.length - digits.length);
    let number = Math.max(Number(digits) + 1, used.nextNames.get(stem) ?? 0);
    const numbered = () =>
      `${stem}${String(number).padStart(digits.length, "0")}`;
    while (used.names.has(numbered())) number += 1;
    next = numbered();
    used.nextNames.set(stem, number + 1);
  }
  used.names.add(next);
  return next;
};

type DrawingIdentity = { id?: string | undefined; xml?: string | undefined };

/**
 * A drawing's modelled number and its captured markup under identities `used`
 * does not hold, which are added to it. Only the identities change: every
 * other byte of the markup stays, and a reference between its own pieces
 * follows the piece it names.
 */
const freshIdentity = (
  { id: modelled, xml }: DrawingIdentity,
  used: DrawingIdentities,
): DrawingIdentity => {
  const numbers = new Map<string, string>();
  const freshNumber = (id: string): string => {
    const held = numbers.get(id);
    if (held !== undefined) return held;
    const own = numericDrawingId(id);
    let fresh = own;
    if (own === undefined || used.numbers.has(own))
      fresh =
        takeDrawingNumber(used) ??
        panic("A package holds every drawing number.");
    else used.numbers.add(own);
    numbers.set(id, String(fresh));
    return String(fresh);
  };
  const freshModelled = () =>
    modelled === undefined ? undefined : freshNumber(modelled);
  if (xml === undefined) return { id: freshModelled() };

  // The identities are read ahead of the rewrite: a reference may precede the
  // piece it names.
  const source = drawingFragment(xml);
  const names = new Map<string, string>();
  scanStreamingXmlElements(source, ({ element }) => {
    if (isDocPr(element)) {
      const id = element.attributes?.["id"];
      if (typeof id === "string") freshNumber(id);
      return;
    }
    for (const attribute of drawingNameAttributes(element).own) {
      const name = element.attributes?.[attribute];
      if (typeof name === "string" && !names.has(name))
        names.set(name, takeDrawingName(name, used));
    }
  });
  const rewrite = rewriteStreamingXmlAttributes(source, (element) => {
    const changes = new Map<string, string>();
    const rename = (attribute: string, fresh: ReadonlyMap<string, string>) => {
      const value = element.attributes?.[attribute];
      const next = typeof value === "string" ? fresh.get(value) : undefined;
      if (next !== undefined) changes.set(attribute, next);
    };
    if (
      isDocPr(element) ||
      (namespaceKind(element.namespaceUri) === "picture" &&
        localName(element) === "cNvPr")
    )
      rename("id", numbers);
    const { own, references } = drawingNameAttributes(element);
    for (const attribute of [...own, ...references]) rename(attribute, names);
    return changes.size === 0 ? null : changes;
  });
  if (rewrite.status !== "rewritten")
    return panic("Captured drawing markup is not readable.");
  return {
    id: freshModelled(),
    xml: rewrite.value.slice(
      DRAWING_FRAGMENT_START.length,
      -DRAWING_FRAGMENT_END.length,
    ),
  };
};

/** `drawing` under identities `used` does not hold, which are added to it. */
export const withFreshDrawingIdentity = (
  drawing: DrawingContent,
  used: DrawingIdentities,
): DrawingContent => {
  const { id, xml } = freshIdentity(
    { id: drawing.image.id, xml: drawing.rawXml },
    used,
  );
  return {
    ...drawing,
    image: { ...drawing.image, ...(id === undefined ? {} : { id }) },
    ...(xml === undefined ? {} : { rawXml: xml }),
  };
};

/**
 * The number of a shape or text box and its captured markup, under identities
 * `used` does not hold, which are added to it.
 */
export const freshShapeIdentity = (
  { shape, alternateContent }: ShapeContent,
  used: DrawingIdentities,
): { id?: string | undefined; verbatimXml?: string | undefined } => {
  const { id, xml } = freshIdentity(
    { id: shape.id, xml: alternateContent?.verbatimXml },
    used,
  );
  return { id, verbatimXml: xml };
};

/** The move halves can share a picture relationship in the same part. Each
 * inline DrawingML object still needs its own docPr ID while pending. */
export const movableTablePictureId = (
  drawing: DrawingContent,
): number | undefined => {
  const id = numericDrawingId(drawing.image.id);
  if (
    id === undefined ||
    drawing.rawXmlMode !== undefined ||
    drawing.image.wrap.type !== "inline" ||
    drawing.image.rId === undefined ||
    drawing.image.hlinkRId !== undefined ||
    drawing.image.hlinkHoverXml !== undefined ||
    drawing.image.docPrExtensions !== undefined
  )
    return undefined;
  if (drawing.rawXml === undefined) return id;

  let docPr = 0;
  let picture = 0;
  let images = 0;
  let portable = true;
  const scanned = scanStreamingXmlElements(
    drawingFragment(drawing.rawXml),
    ({ element, parent }) => {
      if (parent === undefined || !portable) return;
      const kind = namespaceKind(element.namespaceUri);
      const name = localName(element);
      if (
        kind === undefined ||
        name === undefined ||
        !PICTURE_ELEMENTS[kind].has(name)
      ) {
        portable = false;
        return;
      }
      for (const [attribute, value] of Object.entries(
        element.attributes ?? {},
      )) {
        const colon = attribute.indexOf(":");
        if (colon < 0 || attribute.startsWith("xmlns:")) continue;
        const uri = resolveNamespaceUri(
          element.namespaceScope,
          attribute.slice(0, colon),
        );
        if (
          kind !== "drawing" ||
          name !== "blip" ||
          attribute.slice(colon + 1) !== "embed" ||
          (uri !== OOXML_NS.r &&
            uri !==
              "http://purl.oclc.org/ooxml/officeDocument/relationships") ||
          value !== drawing.image.rId
        ) {
          portable = false;
          return;
        }
        images += 1;
      }
      if (kind === "anchor" && name === "docPr") {
        docPr += 1;
        if (element.attributes?.["id"] !== String(id)) portable = false;
      } else if (kind === "picture" && name === "cNvPr") {
        picture += 1;
        const pictureId = element.attributes?.["id"];
        if (pictureId !== "0" && pictureId !== String(id)) portable = false;
      }
    },
  );
  return scanned.status === "scanned" &&
    portable &&
    docPr === 1 &&
    picture === 1 &&
    images === 1
    ? id
    : undefined;
};

type PictureIdentityChange = { source: number; destination: number };

/** Rewrite only the drawing identifiers, preserving the captured picture bytes. */
export const withTablePictureIdentity = (
  drawing: DrawingContent,
  { source, destination }: PictureIdentityChange,
): DrawingContent => {
  if (drawing.rawXmlMode !== undefined) return drawing;
  const image = { ...drawing.image, id: String(destination) };
  if (drawing.rawXml === undefined) return { ...drawing, image };
  const rewrite = rewriteStreamingXmlDecimalAttributes(
    drawingFragment(drawing.rawXml),
    (element) => {
      const picture =
        namespaceKind(element.namespaceUri) === "picture" &&
        localName(element) === "cNvPr";
      return (picture || isDocPr(element)) &&
        element.attributes?.["id"] === String(source)
        ? new Map([["id", String(destination)]])
        : null;
    },
  );
  return rewrite.status === "rewritten"
    ? {
        ...drawing,
        image,
        rawXml: rewrite.value.slice(
          DRAWING_FRAGMENT_START.length,
          -DRAWING_FRAGMENT_END.length,
        ),
      }
    : drawing;
};
