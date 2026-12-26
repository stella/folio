/**
 * Two documents reached by different calls, compared whole: every story and
 * every property, with only the ids and stamps the calls allocated matched by
 * where they first appear.
 */
import { createHash } from "node:crypto";

const idKey = (id: string): string => id.toUpperCase();

export type BaselineIds = {
  paraIds: Set<string>;
  revIds: Set<number>;
  commentIds: Set<string>;
  bookmarkIds: Set<string>;
  numIds: Set<number>;
  abstractNumIds: Set<number>;
};

const isPlainObject = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" &&
  value !== null &&
  !Array.isArray(value) &&
  !(value instanceof Map) &&
  !(value instanceof Set) &&
  !(value instanceof Date) &&
  !(value instanceof Uint8Array) &&
  !(value instanceof ArrayBuffer);

const isRevisionInfo = (obj: Record<string, unknown>): boolean =>
  typeof obj["id"] === "number" && typeof obj["author"] === "string";

const isCommentAnchorType = (type: unknown): boolean =>
  type === "commentRangeStart" ||
  type === "commentRangeEnd" ||
  type === "commentReference";

const isBookmarkType = (type: unknown): boolean =>
  type === "bookmarkStart" || type === "bookmarkEnd";

const contentDigests = new WeakMap<ArrayBufferLike, Map<string, string>>();

/** Binary content by its bytes, read once for every document that shares it. */
const contentOf = (bytes: Uint8Array): { bytes: number; sha256: string } => {
  const range = `${String(bytes.byteOffset)}+${String(bytes.byteLength)}`;
  const digests = contentDigests.get(bytes.buffer) ?? new Map<string, string>();
  contentDigests.set(bytes.buffer, digests);
  const sha256 =
    digests.get(range) ?? createHash("sha256").update(bytes).digest("hex");
  digests.set(range, sha256);
  return { bytes: bytes.byteLength, sha256 };
};

/** The ids `doc` holds, which a comparison keeps as they are. */
export const collectBaselineIds = (doc: unknown): BaselineIds => {
  const baseline: BaselineIds = {
    paraIds: new Set(),
    revIds: new Set(),
    commentIds: new Set(),
    bookmarkIds: new Set(),
    numIds: new Set(),
    abstractNumIds: new Set(),
  };

  const walk = (value: unknown, parentKey?: string): void => {
    if (value === null || value === undefined || typeof value !== "object") {
      return;
    }
    if (value instanceof Map) {
      for (const v of value.values()) walk(v);
      return;
    }
    if (value instanceof Set) {
      for (const v of value) walk(v);
      return;
    }
    if (Array.isArray(value)) {
      for (const item of value) walk(item, parentKey);
      return;
    }
    if (!isPlainObject(value)) return;

    const inComment = parentKey === "comments";
    const revInfo = isRevisionInfo(value);
    const commentAnchor = isCommentAnchorType(value["type"]);
    const bookmark = isBookmarkType(value["type"]);

    for (const [k, v] of Object.entries(value)) {
      if (k === "originalBuffer" || k === "readerCaptures") continue;
      if ((k === "paraId" || k === "paraIdParent") && typeof v === "string") {
        baseline.paraIds.add(idKey(v));
      } else if (revInfo && k === "id" && typeof v === "number") {
        baseline.revIds.add(v);
      } else if (
        (inComment || commentAnchor) &&
        k === "id" &&
        (typeof v === "number" || typeof v === "string")
      ) {
        baseline.commentIds.add(String(v));
      } else if (
        bookmark &&
        k === "id" &&
        (typeof v === "number" || typeof v === "string")
      ) {
        baseline.bookmarkIds.add(String(v));
      } else if (k === "numId" && typeof v === "number") {
        baseline.numIds.add(v);
      } else if (k === "abstractNumId" && typeof v === "number") {
        baseline.abstractNumIds.add(v);
      } else {
        walk(v, k);
      }
    }
  };

  walk(doc);
  return baseline;
};

/**
 * Normalize a full `Document` (all stories, styles, numbering, comments,
 * sections, runs, tables, revisions) for structural equality comparison.
 *
 * Only engine-allocated identifiers and timestamps are replaced by
 * first-appearance correspondence:
 * - non-original `paraId` / `paraIdParent`
 * - non-original revision `info.id`, `resolvesWith`, `takenOverMark`
 * - non-original comment ids, bookmark ids, `numId`, `abstractNumId`
 * - `date` on new revisions and comments, `textId`, `rsid*`, new `nsid`/`tmpl`
 *
 * Every semantic property (text, run formatting, links, paragraph properties,
 * table/cell properties, section properties, pending revisions, comments,
 * numbering definitions, headers, footers, footnotes, endnotes) is preserved.
 */
export const normalizeDocumentForComparison = (
  doc: unknown,
  baseline: BaselineIds,
): unknown => {
  const paraMap = new Map<string, string>();
  const revMap = new Map<number, string>();
  const commentMap = new Map<string, string>();
  const bookmarkMap = new Map<string, string>();
  const numMap = new Map<number, string>();
  const absNumMap = new Map<number, string>();

  const mapPara = (id: string): string => {
    const key = idKey(id);
    if (baseline.paraIds.has(key)) return key;
    let alias = paraMap.get(key);
    if (alias === undefined) {
      alias = `new-p-${String(paraMap.size)}`;
      paraMap.set(key, alias);
    }
    return alias;
  };

  const mapRev = (id: number): number | string => {
    if (baseline.revIds.has(id)) return id;
    let alias = revMap.get(id);
    if (alias === undefined) {
      alias = `new-rev-${String(revMap.size)}`;
      revMap.set(id, alias);
    }
    return alias;
  };

  const mapComment = (id: number | string): string => {
    const key = String(id);
    if (baseline.commentIds.has(key)) return key;
    let alias = commentMap.get(key);
    if (alias === undefined) {
      alias = `new-c-${String(commentMap.size)}`;
      commentMap.set(key, alias);
    }
    return alias;
  };

  const mapBookmark = (id: number | string): string => {
    const key = String(id);
    if (baseline.bookmarkIds.has(key)) return key;
    let alias = bookmarkMap.get(key);
    if (alias === undefined) {
      alias = `new-bm-${String(bookmarkMap.size)}`;
      bookmarkMap.set(key, alias);
    }
    return alias;
  };

  const mapNum = (id: number): number | string => {
    if (baseline.numIds.has(id)) return id;
    let alias = numMap.get(id);
    if (alias === undefined) {
      alias = `new-num-${String(numMap.size)}`;
      numMap.set(id, alias);
    }
    return alias;
  };

  const mapAbsNum = (id: number): number | string => {
    if (baseline.abstractNumIds.has(id)) return id;
    let alias = absNumMap.get(id);
    if (alias === undefined) {
      alias = `new-abs-${String(absNumMap.size)}`;
      absNumMap.set(id, alias);
    }
    return alias;
  };

  const normalize = (value: unknown, parentKey?: string): unknown => {
    if (value === null || value === undefined || typeof value !== "object") {
      return value;
    }
    if (value instanceof Date) return value.toISOString();
    if (value instanceof Uint8Array) return contentOf(value);
    if (value instanceof ArrayBuffer) return contentOf(new Uint8Array(value));
    if (value instanceof Map) {
      return [...value.entries()]
        .toSorted(([a], [b]) => String(a).localeCompare(String(b)))
        .map(([k, v]) => [k, normalize(v)]);
    }
    if (value instanceof Set) {
      return [...value].map((v) => normalize(v));
    }
    if (Array.isArray(value)) {
      return value.map((item) => normalize(item, parentKey));
    }
    if (!isPlainObject(value)) return value;

    // A key in a cut record's lineage names a record like its own id does.
    if (value["space"] === "revision" && typeof value["id"] === "number")
      return { ...value, id: mapRev(value["id"]) };

    const inComment = parentKey === "comments";
    const revInfo = isRevisionInfo(value);
    const commentAnchor = isCommentAnchorType(value["type"]);
    const bookmark = isBookmarkType(value["type"]);
    const isNewAbstractNum =
      typeof value["abstractNumId"] === "number" &&
      !baseline.abstractNumIds.has(value["abstractNumId"]);

    // What stood before keeps its date; a new record has the date of its call.
    const ownId = value["id"];
    const stampedByCall =
      (revInfo && typeof ownId === "number" && !baseline.revIds.has(ownId)) ||
      (inComment &&
        (typeof ownId === "number" || typeof ownId === "string") &&
        !baseline.commentIds.has(String(ownId)));

    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value)) {
      if (v === undefined) continue;
      if (k === "originalBuffer" || k === "readerCaptures") continue;
      if (k.startsWith("rsid")) continue;
      if (k === "textId" && typeof v === "string") {
        out[k] = "<textId>";
        continue;
      }
      if ((k === "paraId" || k === "paraIdParent") && typeof v === "string") {
        out[k] = mapPara(v);
        continue;
      }
      if (revInfo && k === "id" && typeof v === "number") {
        out[k] = mapRev(v);
        continue;
      }
      if (k === "date" && typeof v === "string" && stampedByCall) {
        out[k] = "<date>";
        continue;
      }
      if (k === "resolvesWith") {
        if (typeof v === "number") {
          out[k] = mapRev(v);
        } else if (isPlainObject(v)) {
          const rw: Record<string, unknown> = {};
          for (const [rk, rv] of Object.entries(v)) {
            if (rv === undefined) continue;
            if (
              (rk === "value" || rk === "takenOverMark") &&
              typeof rv === "number"
            ) {
              rw[rk] = mapRev(rv);
            } else {
              rw[rk] = normalize(rv, rk);
            }
          }
          out[k] = rw;
        } else {
          out[k] = normalize(v, k);
        }
        continue;
      }
      if (k === "takenOverMark" && typeof v === "number") {
        out[k] = mapRev(v);
        continue;
      }
      if (
        (k === "destinationMark" ||
          k === "fromRevision" ||
          k === "toRevision") &&
        typeof v === "number"
      ) {
        out[k] = mapRev(v);
        continue;
      }
      if (
        (k === "emptyOwner" ||
          ((k === "destination" || k === "source") &&
            "destinationMark" in value)) &&
        typeof v === "string"
      ) {
        out[k] = mapPara(v);
        continue;
      }
      if (
        (k === "revisionIds" || k === "rows" || k === "blockers") &&
        Array.isArray(v) &&
        v.every((item) => typeof item === "number")
      ) {
        out[k] = v.map((id) => mapRev(id));
        continue;
      }
      if (
        k === "revisions" &&
        Array.isArray(v) &&
        v.every(
          (row) =>
            Array.isArray(row) && row.every((item) => typeof item === "number"),
        )
      ) {
        out[k] = v.map((row) =>
          Array.isArray(row)
            ? row.map((id) => (typeof id === "number" ? mapRev(id) : id))
            : row,
        );
        continue;
      }
      if (
        k === "paragraphs" &&
        Array.isArray(v) &&
        v.every(
          (row) =>
            Array.isArray(row) && row.every((item) => typeof item === "string"),
        )
      ) {
        out[k] = v.map((row) =>
          Array.isArray(row)
            ? row.map((id) => (typeof id === "string" ? mapPara(id) : id))
            : row,
        );
        continue;
      }
      if (
        k === "id" &&
        typeof v === "number" &&
        ("geometryChange" in value ||
          "columns" in value ||
          parentKey === "gridChange")
      ) {
        out[k] = mapRev(v);
        continue;
      }
      if (
        (inComment || commentAnchor) &&
        k === "id" &&
        (typeof v === "number" || typeof v === "string")
      ) {
        out[k] = mapComment(v);
        continue;
      }
      if (
        bookmark &&
        k === "id" &&
        (typeof v === "number" || typeof v === "string")
      ) {
        out[k] = mapBookmark(v);
        continue;
      }
      if (k === "numId" && typeof v === "number") {
        out[k] = mapNum(v);
        continue;
      }
      if (k === "abstractNumId" && typeof v === "number") {
        out[k] = mapAbsNum(v);
        continue;
      }
      if (
        isNewAbstractNum &&
        (k === "nsid" || k === "tmpl") &&
        typeof v === "string"
      ) {
        out[k] = `<${k}>`;
        continue;
      }
      out[k] = normalize(v, k);
    }
    return out;
  };

  return normalize(doc);
};
