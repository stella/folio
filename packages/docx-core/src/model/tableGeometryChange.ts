import { isRevisionId, MAX_REVISION_ID } from "./content";
import {
  MAX_TABLE_GEOMETRY_HISTORY_LENGTH,
  MAX_TABLE_PICTURE_ID,
  type TableGridChange,
} from "./formatting";

const record = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

type GeometryChange = NonNullable<TableGridChange["geometryChange"]>;
type CellReplacement = NonNullable<
  Extract<GeometryChange, { readonly type: "mergeCells" }>["replacement"]
>;
type TableMove = NonNullable<
  Extract<GeometryChange, { readonly type: "mergeCells" }>["moves"]
>[number];
type NestedTableMove = NonNullable<
  Extract<GeometryChange, { readonly type: "mergeCells" }>["nestedMoves"]
>[number];
type ValidHandoff = (source: number, destination: number) => boolean;

const isPair = (value: unknown): value is readonly [unknown, unknown] =>
  Array.isArray(value) && value.length === 2;

const validIdentityHandoffs = (
  value: unknown,
  valid: ValidHandoff,
): boolean => {
  if (value === undefined) return true;
  if (!Array.isArray(value) || value.length === 0) return false;
  const authored = new Set<number>();
  const temporary = new Set<number>();
  for (const pair of value) {
    if (!isPair(pair)) return false;
    const [source, destination] = pair;
    if (
      typeof source !== "number" ||
      typeof destination !== "number" ||
      !valid(source, destination) ||
      source === destination ||
      authored.has(source) ||
      temporary.has(destination)
    )
      return false;
    authored.add(source);
    temporary.add(destination);
  }
  return [...authored].every((source) => !temporary.has(source));
};
const validControlHandoff: ValidHandoff = (source, destination) =>
  Number.isInteger(source) &&
  source >= -MAX_REVISION_ID - 1 &&
  source <= MAX_REVISION_ID &&
  isRevisionId(destination);
const validPictureId = (id: number) =>
  Number.isInteger(id) && id > 0 && id <= MAX_TABLE_PICTURE_ID;
const validPictureHandoff: ValidHandoff = (source, destination) =>
  validPictureId(source) && validPictureId(destination);
const validRevisionHandoff: ValidHandoff = (source, destination) =>
  isRevisionId(source) && isRevisionId(destination);

const validMoveRangeHandoffs = (value: unknown): boolean => {
  if (value === undefined) return true;
  if (!Array.isArray(value) || value.length === 0) return false;
  const ids = new Set<number>();
  const names = new Set<string>();
  for (const pair of value) {
    if (!isPair(pair)) return false;
    for (const range of pair) {
      if (!record(range)) return false;
      const { fromRange, toRange, name } = range;
      if (
        !isRevisionId(fromRange) ||
        !isRevisionId(toRange) ||
        fromRange === toRange ||
        typeof name !== "string" ||
        name.length === 0 ||
        ids.has(fromRange) ||
        ids.has(toRange) ||
        names.has(name)
      )
        return false;
      ids.add(fromRange);
      ids.add(toRange);
      names.add(name);
    }
  }
  return true;
};

const validBookmarkHandoffs = (value: unknown): boolean => {
  if (value === undefined) return true;
  if (!Array.isArray(value) || value.length === 0) return false;
  const ids = new Set<number>();
  const names = new Set<string>();
  for (const pair of value) {
    if (!isPair(pair)) return false;
    for (const bookmark of pair) {
      if (!record(bookmark)) return false;
      const { id, name } = bookmark;
      if (!isRevisionId(id) || typeof name !== "string" || name.length === 0)
        return false;
      const key = name.toLowerCase();
      if (ids.has(id) || names.has(key)) return false;
      ids.add(id);
      names.add(key);
    }
  }
  return true;
};

const isTableMove = (value: unknown): value is TableMove =>
  record(value) &&
  typeof value["source"] === "string" &&
  typeof value["destination"] === "string" &&
  isRevisionId(value["destinationMark"]) &&
  ((value["kind"] === "empty" &&
    value["controls"] === undefined &&
    value["pictures"] === undefined &&
    value["bookmarks"] === undefined) ||
    (value["kind"] === undefined &&
      isRevisionId(value["fromRevision"]) &&
      isRevisionId(value["toRevision"]) &&
      isRevisionId(value["fromRange"]) &&
      isRevisionId(value["toRange"]) &&
      validIdentityHandoffs(value["controls"], validControlHandoff) &&
      validIdentityHandoffs(value["pictures"], validPictureHandoff) &&
      validBookmarkHandoffs(value["bookmarks"])));
const isNestedTableMove = (value: unknown): value is NestedTableMove => {
  if (!record(value)) return false;
  const rows = value["rows"];
  const paragraphs = value["paragraphs"];
  const omittedTable = value["omittedTable"];
  return (
    Array.isArray(rows) &&
    rows.every(isRevisionId) &&
    new Set(rows).size === rows.length &&
    Array.isArray(paragraphs) &&
    (omittedTable === undefined
      ? rows.length > 0 || paragraphs.length > 0
      : rows.length === 0 &&
        paragraphs.length === 0 &&
        Array.isArray(omittedTable) &&
        omittedTable.length === 2 &&
        omittedTable.every(isRevisionId) &&
        omittedTable[0] !== omittedTable[1]) &&
    paragraphs.every(
      (pair) =>
        Array.isArray(pair) &&
        pair.length === 2 &&
        pair.every((id) => typeof id === "string" && /^[\da-f]{8}$/iu.test(id)),
    ) &&
    validIdentityHandoffs(value["revisions"], validRevisionHandoff) &&
    validMoveRangeHandoffs(value["moveRanges"]) &&
    validBookmarkHandoffs(value["bookmarks"]) &&
    validIdentityHandoffs(value["controls"], validControlHandoff) &&
    validIdentityHandoffs(value["pictures"], validPictureHandoff)
  );
};
const validReplacementMoves = (value: unknown): boolean => {
  if (value === undefined) return true;
  if (!Array.isArray(value) || !validMoveRangeHandoffs(value)) return false;
  const revisions = new Set<number>();
  for (const pair of value) {
    if (!isPair(pair)) return false;
    for (const move of pair) {
      if (!record(move)) return false;
      for (const id of [move["fromRevision"], move["toRevision"]]) {
        if (!isRevisionId(id) || revisions.has(id)) return false;
        revisions.add(id);
      }
    }
  }
  return true;
};

const validSharedMove = (value: unknown): boolean => {
  if (value === undefined) return true;
  if (
    !record(value) ||
    (value["kind"] !== "moveFrom" && value["kind"] !== "moveTo")
  )
    return false;
  const authored = value["authored"];
  const copyRevision = value["copyRevision"];
  return (
    record(authored) &&
    isRevisionId(authored["fromRange"]) &&
    isRevisionId(authored["toRange"]) &&
    authored["fromRange"] !== authored["toRange"] &&
    typeof authored["name"] === "string" &&
    authored["name"].length > 0 &&
    isRevisionId(authored["fromRevision"]) &&
    isRevisionId(authored["toRevision"]) &&
    isRevisionId(copyRevision) &&
    new Set([authored["fromRevision"], authored["toRevision"], copyRevision])
      .size === 3
  );
};

const isCellReplacement = (value: unknown): value is CellReplacement =>
  record(value) &&
  isRevisionId(value["insertion"]) &&
  Array.isArray(value["deletions"]) &&
  value["deletions"].length >= 2 &&
  value["deletions"].every(isRevisionId) &&
  new Set(value["deletions"]).size === value["deletions"].length &&
  !value["deletions"].includes(value["insertion"]) &&
  Array.isArray(value["paragraphs"]) &&
  value["paragraphs"].length > 0 &&
  value["paragraphs"].every(
    (pair) =>
      Array.isArray(pair) &&
      pair.length === 2 &&
      pair.every((id) => typeof id === "string" && /^[\da-f]{8}$/iu.test(id)),
  ) &&
  validIdentityHandoffs(value["controls"], validControlHandoff) &&
  validBookmarkHandoffs(value["bookmarks"]) &&
  (value["sharedMoves"] === undefined ||
    (Array.isArray(value["sharedMoves"]) &&
      value["sharedMoves"].length === 1 &&
      value["sharedMoves"].every(validSharedMove) &&
      value["moves"] === undefined)) &&
  validReplacementMoves(value["moves"]);

/**
 * Whether `value` is a grid's recorded geometry change: the one check the
 * reader, the writer and the wire hold a stored or received history to.
 */
export const isTableGeometryChange = (
  value: unknown,
): value is NonNullable<TableGridChange["geometryChange"]> => {
  if (
    !record(value) ||
    (value["type"] !== "deleteColumn" && value["type"] !== "mergeCells") ||
    Object.keys(value).some(
      (key) =>
        key !== "type" &&
        key !== "revisionIds" &&
        (value["type"] !== "mergeCells" ||
          (key !== "moves" &&
            key !== "nestedMoves" &&
            key !== "emptyOwner" &&
            key !== "replacement")),
    )
  )
    return false;
  const ids = value["revisionIds"];
  const moves = value["moves"];
  const nestedMoves = value["nestedMoves"];
  const emptyOwner = value["emptyOwner"];
  const replacement = value["replacement"];
  return (
    Array.isArray(ids) &&
    ids.length > 0 &&
    ids.every(isRevisionId) &&
    new Set(ids).size === ids.length &&
    (moves === undefined ||
      (value["type"] === "mergeCells" &&
        Array.isArray(moves) &&
        moves.every(isTableMove))) &&
    (nestedMoves === undefined ||
      (value["type"] === "mergeCells" &&
        Array.isArray(nestedMoves) &&
        nestedMoves.every(isNestedTableMove) &&
        JSON.stringify(value).length <= MAX_TABLE_GEOMETRY_HISTORY_LENGTH)) &&
    (emptyOwner === undefined ||
      (value["type"] === "mergeCells" && typeof emptyOwner === "string")) &&
    (replacement === undefined ||
      (value["type"] === "mergeCells" &&
        moves === undefined &&
        nestedMoves === undefined &&
        emptyOwner === undefined &&
        isCellReplacement(replacement) &&
        JSON.stringify(value).length <= MAX_TABLE_GEOMETRY_HISTORY_LENGTH))
  );
};
