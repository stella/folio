import { type Document, MAX_REVISION_ID } from "../model/document";
import { sourceIdsTakenForRevisions } from "./idLease";
import {
  annotationSequence,
  IDENTITY_SPACES,
  type IdentityKeyIndex,
  type IdentityKeySequence,
  type IdentitySpace,
  packageAnnotationKeyIndex,
  packageIdentityKeyIndex,
  packageParagraphIdIndex,
  packageReservedKeyIndex,
  paragraphIdSequence,
  slotKey,
} from "./ids";

/** Which ids of a package are taken, asked one id at a time. */
type IdOccupancy<Key> = {
  has: (key: Key) => boolean;
  occupiedPrefixEnd: (limit: number) => number;
};

export type PackageIdOccupancy = {
  /** Revision ids records carry or pending cut references reserve. */
  revisions: IdOccupancy<number>;
  /** Content-control ids, likewise. */
  controls: IdOccupancy<number>;
  /** Paragraph ids, by {@link idKey}. */
  paragraphs: IdOccupancy<string>;
};

const sequenceFor = (space: IdentitySpace): IdentityKeySequence => ({
  keyOf: (id) => slotKey({ space, id }),
  numberOf: (key) =>
    key.startsWith(`${space}:`)
      ? Number(key.slice(space.length + 1))
      : undefined,
});

const revisionSequence = sequenceFor(IDENTITY_SPACES.REVISION);
const controlSequence = sequenceFor(IDENTITY_SPACES.CONTROL);

/**
 * The ids a document holds, read from its package's kept key indexes: each is
 * derived from a package indexed before it along the paths an edit changed,
 * so a new version is answered without a census of the whole package.
 *
 * Revisions share their id space with annotations, so a revision id also
 * counts as held when a bookmark, comment mark or move range of the model
 * carries it, or when the opened package's records or annotations did,
 * whether or not the model kept them.
 */
export const packageIdOccupancy = (
  document: Pick<Document, "package" | "originalBuffer">,
): PackageIdOccupancy => {
  const pkg = document.package;
  const identities = packageIdentityKeyIndex(pkg);
  const reserved = packageReservedKeyIndex(pkg);
  const paragraphs = packageParagraphIdIndex(pkg);
  const inSpace = (
    sequence: IdentityKeySequence,
    shared:
      | {
          annotations: IdentityKeyIndex;
          source: ReadonlySet<number> | undefined;
        }
      | undefined,
  ) => ({
    has: (id: number) => {
      const key = sequence.keyOf(id);
      return (
        identities.has(key) ||
        reserved.has(key) ||
        shared?.annotations.has(annotationSequence.keyOf(id)) === true ||
        shared?.source?.has(id) === true
      );
    },
    occupiedPrefixEnd: (limit: number) =>
      Math.max(
        identities.firstMissing(sequence, limit),
        reserved.firstMissing(sequence, limit),
      ),
  });
  return {
    revisions: inSpace(revisionSequence, {
      annotations: packageAnnotationKeyIndex(pkg),
      source: sourceIdsTakenForRevisions(document),
    }),
    controls: inSpace(controlSequence, undefined),
    paragraphs: {
      has: (key) => paragraphs.has(key),
      occupiedPrefixEnd: (limit) =>
        paragraphs.firstMissing(paragraphIdSequence, limit),
    },
  };
};

/**
 * Whether anything in `document` holds an id of the space revisions and
 * annotations share: a revision, a comment, a model marker, or a record or
 * annotation of the opened package. Read on the first question.
 */
export const sharedSpaceTaken = (
  document: Pick<Document, "package" | "originalBuffer">,
): ((id: number) => boolean) => {
  let held:
    { occupied: IdOccupancy<number>; comments: Set<number> } | undefined;
  return (id) => {
    held ??= {
      occupied: packageIdOccupancy(document).revisions,
      comments: commentIdsOf(document),
    };
    return held.occupied.has(id) || held.comments.has(id);
  };
};

const commentIdsOf = (document: Pick<Document, "package">): Set<number> =>
  new Set(
    (document.package.document.comments ?? []).map((comment) => comment.id),
  );

/**
 * Every id {@link sharedSpaceTaken} answers as held, listed from the same
 * sources: what a seed above them all, or a lease around them, reads.
 */
export const sharedSpaceIds = (
  document: Pick<Document, "package" | "originalBuffer">,
): Set<number> => {
  const pkg = document.package;
  const ids = commentIdsOf(document);
  const addKeys = (index: IdentityKeyIndex, sequence: IdentityKeySequence) => {
    for (const [key, count] of index.counts()) {
      if (count <= 0) continue;
      const id = sequence.numberOf(key);
      if (id !== undefined && Number.isSafeInteger(id)) ids.add(id);
    }
  };
  addKeys(packageIdentityKeyIndex(pkg), revisionSequence);
  addKeys(packageReservedKeyIndex(pkg), revisionSequence);
  addKeys(packageAnnotationKeyIndex(pkg), annotationSequence);
  for (const id of sourceIdsTakenForRevisions(document) ?? []) ids.add(id);
  return ids;
};

/**
 * Takes the lowest ids of the shared space that nothing in `document` holds
 * (see {@link sharedSpaceTaken}) nor `reserved`, and none twice. Every
 * annotation id one edit mints comes from one of these.
 */
export const sharedSpaceIdAllocator = (
  document: Pick<Document, "package" | "originalBuffer">,
  reserved: ReadonlySet<number>,
): (() => number | undefined) => {
  const taken = sharedSpaceTaken(document);
  let next = 1;
  return () => {
    while (next <= MAX_REVISION_ID && (taken(next) || reserved.has(next)))
      next += 1;
    if (next > MAX_REVISION_ID) return undefined;
    next += 1;
    return next - 1;
  };
};
