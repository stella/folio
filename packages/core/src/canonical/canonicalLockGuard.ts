import {
  type ContentControlLock,
  contentControlLockAllows,
  lockedControlMessage,
  type LockedControlViolation,
  locksContent,
  locksControl,
} from "@stll/docx-core/model";
import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  documentStories,
  findStoryBody,
  type OpStory,
  REVISION_DECISIONS,
} from "@stll/docx-core/ops";

import {
  isCompositePict,
  refingerprintShapeAlternateContent as refingerprint,
  replayableShapeAlternateContent,
} from "../docx/shapeAlternateContent";
import type { ShapeContent } from "../types/content";
import type { Document } from "../types/document";

/** A revision wrapper a control stands inside, outermost first. */
type StandingRevision = { kind: string; id: number };

type Control = {
  lock: ContentControlLock | undefined;
  signature: string;
  /** The revisions around the control: resolving one changes what it holds. */
  standing: readonly StandingRevision[];
};

const REVISION_WRAPPERS: ReadonlySet<string> = new Set([
  "insertion",
  "deletion",
  "moveFrom",
  "moveTo",
]);
/** The wrappers that, standing newly around a control, remove it once taken. */
const PENDING_REMOVALS: ReadonlySet<string> = new Set(["deletion", "moveFrom"]);

/** `standing`, with `node` added when it is a revision wrapper. */
const standingWithin = (
  node: { type?: unknown; info?: { id?: unknown } },
  standing: readonly StandingRevision[],
): readonly StandingRevision[] =>
  typeof node.type === "string" &&
  REVISION_WRAPPERS.has(node.type) &&
  typeof node.info?.id === "number"
    ? [...standing, { kind: node.type, id: node.info.id }]
    : standing;

/**
 * Whether a control kept by a change stands as it did: under the same
 * revisions, or newly under a pending removal, which is judged once taken.
 * Resolving a revision around it changes what its content is.
 */
const standsAsBefore = (
  before: readonly StandingRevision[],
  now: readonly StandingRevision[],
): boolean => {
  const same = (left: StandingRevision, right: StandingRevision) =>
    left.kind === right.kind && left.id === right.id;
  if (!before.every((revision) => now.some((held) => same(held, revision))))
    return false;
  return now.every(
    (revision) =>
      before.some((held) => same(held, revision)) ||
      PENDING_REMOVALS.has(revision.kind),
  );
};

/** Comment marks, anchors and identities: what a lock does not hold still. */
const IGNORED_KEYS = new Set(["paraId", "textId"]);
const IGNORED_ITEMS = new Set([
  "commentRangeStart",
  "commentRangeEnd",
  "commentReference",
]);
const isIgnoredItem = (item: unknown) =>
  typeof item === "object" &&
  item !== null &&
  "type" in item &&
  IGNORED_ITEMS.has(String(item.type));
const isRevisionIdentity = (key: string, value: unknown) =>
  key === "preservedAttributes" && Array.isArray(value);

/** What a control holds, as the lock judges it. */
const signatureOf = (content: unknown): string =>
  JSON.stringify(content, (key, value: unknown) => {
    if (IGNORED_KEYS.has(key)) return undefined;
    if (isRevisionIdentity(key, value))
      return (value as { name?: unknown }[]).filter(
        ({ name }) => typeof name !== "string" || !name.startsWith("rsid"),
      );
    if (Array.isArray(value))
      return value.filter((item) => !isIgnoredItem(item));
    return value;
  });

const storyKey = (story: OpStory) => {
  if (story === "main") return "main";
  return "rId" in story
    ? `${story.kind}:${story.rId}`
    : `${story.kind}:${String(story.id)}`;
};

type ControlEntry =
  { drawing: ShapeContent } | { id: number | undefined; control: Control };

/** The content controls inside one value, in document order. */
const collectControls = (
  value: unknown,
  into: ControlEntry[],
  standing: readonly StandingRevision[] = [],
): void => {
  if (Array.isArray(value)) {
    for (const item of value) collectControls(item, into, standing);
    return;
  }
  if (typeof value !== "object" || value === null) return;
  const node = value as {
    type?: unknown;
    info?: { id?: unknown };
    properties?: { id?: number; lock?: ContentControlLock };
    content?: unknown;
  };
  if (node.type === "shape" && "shape" in value)
    into.push({ drawing: value as ShapeContent });
  if (node.type === "blockSdt" || node.type === "inlineSdt")
    into.push({
      id: node.properties?.id,
      control: {
        lock: node.properties?.lock,
        signature: signatureOf(node.content),
        standing,
      },
    });
  const within = standingWithin(node, standing);
  for (const child of Object.values(value))
    collectControls(child, into, within);
};

// An operation leaves every block it does not name the same object, and never
// changes a block in place, so a block's controls are read once. Typing then
// reads the one block it edits instead of the whole document.
const blockControls = new WeakMap<object, readonly ControlEntry[]>();
const controlsInBlock = (block: object): readonly ControlEntry[] => {
  let entries = blockControls.get(block);
  if (entries === undefined) {
    const collected: ControlEntry[] = [];
    collectControls(block, collected);
    entries = collected;
    blockControls.set(block, entries);
  }
  return entries;
};

/** Opening can rebuild a box, for example to close a table. */
export const carryDrawingCaptures = (before: Document, after: Document) => {
  for (const story of documentStories(before)) {
    const source = findStoryBody(before, story)?.content;
    const target = findStoryBody(after, story)?.content;
    if (!source || !target || source === target) continue;
    const originals = new Map<object, string | null>();
    for (const [i, block] of source.entries()) {
      if (target[i] === block) continue;
      for (const entry of controlsInBlock(block)) {
        if (!("drawing" in entry)) continue;
        const item = entry.drawing;
        const capture = item.alternateContent;
        // A shared capture must match every changed copy.
        if (capture && isCompositePict(item) && originals.get(capture) !== null)
          originals.set(capture, replayableShapeAlternateContent(item) ?? null);
      }
    }
    if (!originals.size) continue;
    for (const [i, block] of target.entries()) {
      if (source[i] === block) continue;
      for (const entry of controlsInBlock(block).toReversed()) {
        if (!("drawing" in entry)) continue;
        const item = entry.drawing;
        const capture = item.alternateContent;
        const xml = capture && originals.get(capture);
        if (xml && !replayableShapeAlternateContent(item)) {
          item.alternateContent = refingerprint(item.shape, xml);
          // A control around the drawing was signed with the old capture.
          blockControls.delete(block);
        }
      }
    }
  }
};

// Multiple shapes can share a drawing id, including ordinary boxes beside
// captured ones. Each surviving shape must match one original occurrence.
// Removing the whole drawing is allowed.
type Drawings = Map<string, (string | undefined)[]>;
const protectedDrawings = new WeakSet<Document>();
const drawings = new WeakMap<Document, Drawings>();
export const compositeDrawingLock: LockedControlViolation = {
  lock: "contentLocked",
  change: "editContent",
};
/** A sentence naming what a lock refused: a content control or a drawing. */
export const lockMessage = (violation: LockedControlViolation): string =>
  violation === compositeDrawingLock
    ? "the change reaches inside a drawing kept as the file holds it, which cannot be edited here."
    : lockedControlMessage(violation);
const changesDrawing = (before: Drawings, after: Document): boolean => {
  if (!drawings.has(after)) controlsOf(after);
  for (const [key, originals] of before) {
    if (!originals.some(Boolean)) continue;
    const unmatched = originals.slice();
    for (const xml of drawings.get(after)?.get(key) ?? []) {
      const index = unmatched.indexOf(xml);
      if (index < 0) return true;
      unmatched.splice(index, 1);
    }
  }
  return false;
};

/**
 * Every content control in the document, keyed by its story and `w:id`, or by
 * its order among the controls without one.
 */
export const controlsOf = (document: Document): Map<string, Control> => {
  const controls = new Map<string, Control>();
  const pictures: Drawings = new Map();
  for (const story of documentStories(document)) {
    const body = findStoryBody(document, story);
    if (body === undefined) continue;
    let anonymous = 0;
    for (const block of body.content) {
      for (const entry of controlsInBlock(block)) {
        if ("drawing" in entry) {
          const { drawing } = entry;
          const key = storyKey(story) + "#" + String(drawing.shape.id);
          const group = pictures.get(key) ?? [];
          group.push(
            isCompositePict(drawing)
              ? replayableShapeAlternateContent(drawing)
              : undefined,
          );
          pictures.set(key, group);
          continue;
        }
        const { id, control } = entry;
        const key = `${storyKey(story)}#${id === undefined ? `anonymous ${String(anonymous++)}` : String(id)}`;
        controls.set(key, control);
      }
    }
  }
  for (const group of pictures.values())
    if (group.some(Boolean)) protectedDrawings.add(document);
  drawings.set(document, pictures);
  return controls;
};

/**
 * The same map read from the whole document in one walk, with no reuse: the
 * reference the block reads above must equal.
 */
export const controlsOfWholeDocument = (
  document: Document,
): Map<string, Control> => {
  const controls = new Map<string, Control>();
  for (const story of documentStories(document)) {
    const body = findStoryBody(document, story);
    if (body === undefined) continue;
    let anonymous = 0;
    const visit = (
      value: unknown,
      standing: readonly StandingRevision[] = [],
    ): void => {
      if (Array.isArray(value)) {
        for (const item of value) visit(item, standing);
        return;
      }
      if (typeof value !== "object" || value === null) return;
      const node = value as {
        type?: unknown;
        info?: { id?: unknown };
        properties?: { id?: number; lock?: ContentControlLock };
        content?: unknown;
      };
      if (node.type === "blockSdt" || node.type === "inlineSdt") {
        const id = node.properties?.id;
        const key = `${storyKey(story)}#${id === undefined ? `anonymous ${String(anonymous++)}` : String(id)}`;
        controls.set(key, {
          lock: node.properties?.lock,
          signature: signatureOf(node.content),
          standing,
        });
      }
      const within = standingWithin(node, standing);
      for (const child of Object.values(value)) visit(child, within);
    };
    visit(body.content);
  }
  return controls;
};

const lockedControls = new WeakMap<Document, Map<string, Control>>();
const lockedIn = (document: Document) => {
  let locked = lockedControls.get(document);
  if (locked === undefined) {
    locked = new Map(
      [...controlsOf(document)].filter(
        ([, { lock }]) => locksContent(lock) || locksControl(lock),
      ),
    );
    lockedControls.set(document, locked);
  }
  return locked;
};

/** Only locks present in the source can hold a resolution. */
export const hasLockedControls = (document: Document): boolean =>
  lockedIn(document).size > 0 || protectedDrawings.has(document);

/** What `after` does to the locked controls `locked` lists, read as it stands. */
const violationIn = (
  locked: ReadonlyMap<string, Control>,
  after: Document,
): LockedControlViolation | null => {
  const now = controlsOf(after);
  for (const [key, { lock, signature, standing }] of locked) {
    if (lock === undefined) continue;
    const kept = now.get(key);
    if (kept === undefined) {
      if (!contentControlLockAllows(lock, "removeControl"))
        return { lock, change: "removeControl" };
    } else if (
      (kept.signature !== signature ||
        !standsAsBefore(standing, kept.standing)) &&
      !contentControlLockAllows(lock, "editContent")
    )
      return { lock, change: "editContent" };
  }
  return null;
};

/** The ids of the revision records in one story. */
const revisionIdsIn = (document: Document, story: OpStory): Set<number> => {
  const ids = new Set<number>();
  const visit = (value: unknown): void => {
    if (Array.isArray(value)) {
      for (const item of value) visit(item);
      return;
    }
    if (typeof value !== "object" || value === null) return;
    if (
      "info" in value &&
      typeof value.info === "object" &&
      value.info !== null &&
      "id" in value.info &&
      typeof value.info.id === "number" &&
      "author" in value.info
    )
      ids.add(value.info.id);
    for (const child of Object.values(value)) visit(child);
  };
  visit(findStoryBody(document, story)?.content);
  return ids;
};

/**
 * `after` with the revisions it records and `before` does not accepted: what
 * a tracked change does once it is taken. `undefined` when it records none,
 * or when the resolution refuses one, which leaves the change judged as it
 * stands.
 */
const acceptedNewRevisions = (
  before: Document,
  after: Document,
): Document | undefined => {
  const ops: DocumentOp[] = [];
  for (const story of documentStories(after)) {
    const earlier = revisionIdsIn(before, story);
    const added = [...revisionIdsIn(after, story)].filter(
      (id) => !earlier.has(id),
    );
    if (added.length > 0)
      ops.push({
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story,
        revisionIds: added,
        decision: REVISION_DECISIONS.ACCEPT,
      });
  }
  if (ops.length === 0) return undefined;
  const accepted = applyDocumentOps(after, ops);
  return accepted.isOk() ? accepted.value.document : undefined;
};

/**
 * How a change is admitted against content-control locks.
 *
 * - `edit`: judged on its result; the locks hold.
 * - `restage`: rebuilds a pending suggestion recorded before the save. No new
 *   edit, so a lock that arrived since does not refuse it, while resolving
 *   the suggestion stays under the lock.
 * - `comparison`: writes and resolves the differences two documents already
 *   hold. The locks guard editing a document, not reporting how it differs,
 *   so they hold none of a comparison's changes.
 */
export const CANONICAL_ADMISSION: {
  readonly edit: "edit";
  readonly restage: "restage";
  readonly comparison: "comparison";
} = {
  edit: "edit",
  restage: "restage",
  comparison: "comparison",
} as const;
export type CanonicalAdmission =
  (typeof CANONICAL_ADMISSION)[keyof typeof CANONICAL_ADMISSION];

/** Whether content-control locks hold a change admitted as `admission`: the one predicate every lock check asks. */
export const contentControlLocksHold = (
  admission: CanonicalAdmission,
): boolean => admission === CANONICAL_ADMISSION.edit;

type LockViolationOptions = {
  before: Document;
  after: Document;
  admission: CanonicalAdmission;
  checkDrawings?: boolean;
};

/**
 * What a change from `before` to `after` does to a locked content control,
 * judged on the result rather than the steps that produced it, so every path
 * into the session meets the same rule. A tracked change is judged as it
 * stands and once accepted: a pending deletion of a control's text edits it,
 * and one of the control removes it, when accepted. A change the locks do not
 * hold (`contentControlLocksHold`) violates none.
 */
export const lockViolationBetween = ({
  before,
  after,
  admission,
  checkDrawings = true,
}: LockViolationOptions): LockedControlViolation | null => {
  if (before === after || admission === CANONICAL_ADMISSION.comparison)
    return null;
  // Restaging must not make an unrepresentable drawing edit live again.
  const locked = lockedIn(before);
  const pictures = drawings.get(before);
  if (
    checkDrawings &&
    pictures &&
    protectedDrawings.has(before) &&
    changesDrawing(pictures, after)
  )
    return compositeDrawingLock;
  if (!contentControlLocksHold(admission) || !locked.size) return null;
  const standing = violationIn(locked, after);
  if (standing !== null) return standing;
  const accepted = acceptedNewRevisions(before, after);
  return accepted === undefined ? null : violationIn(locked, accepted);
};
