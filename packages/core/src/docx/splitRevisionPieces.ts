import {
  parseSplitResolutionPiece,
  splitPieceAttribute,
  type SplitResolutionPiece,
} from "./reviewResolutionProvenance";
import { cloneElement, getChildElements, type XmlElement } from "./xmlParser";

/**
 * The pieces of changes and wrappers the serializer wrote as several
 * elements around a lifted link, by the record each was read into. The
 * paragraph parser puts them back together once a paragraph is read.
 */
export const splitPieces: WeakMap<object, SplitResolutionPiece> = new WeakMap();

/** Record that `record` was read from `node`, a piece of a split element. */
export const tagSplitPiece = (node: XmlElement, record: object): void => {
  const split = parseSplitResolutionPiece(node);
  if (split !== undefined) splitPieces.set(record, split);
};

/** Whether anything in `element` is marked as a piece of a split element. */
export const holdsSplitPiece = (element: XmlElement): boolean =>
  getChildElements(element).some(
    (child) =>
      splitPieceAttribute(child) !== undefined || holdsSplitPiece(child),
  );

/** `element` with every split mark in it left out. */
export const withoutSplitPieces = (element: XmlElement): XmlElement => {
  const attribute = splitPieceAttribute(element);
  return cloneElement(element, {
    ...(attribute === undefined
      ? {}
      : {
          attributes: Object.fromEntries(
            Object.entries(element.attributes ?? {}).filter(
              ([name]) => name !== attribute,
            ),
          ),
        }),
    ...(element.elements === undefined
      ? {}
      : { elements: element.elements.map(withoutSplitPieces) }),
  });
};
