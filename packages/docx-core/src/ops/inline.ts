/**
 * Edits over a paragraph's content in its logical offset space.
 *
 * Every function here is pure: it returns new arrays and records along the
 * path it changed and hands back every child it did not change as the same
 * object, so an untouched run is `===` to its input.
 */

import { panic } from "better-result";

import type {
  ComplexField,
  ParagraphContent,
  Run,
  RunContent,
  RunPropertyChange,
  TextFormatting,
} from "../model/document";
import { structurallyEqual } from "./equality";
import {
  alikeDepth,
  asParagraphContent,
  childNodes,
  compareGaps,
  fieldResultOf,
  type Gap,
  type InlineNode,
  isParagraphContent,
  type LeafPlace,
  leafPlaces,
  mergeLists,
  partitionContent,
  rebuildNode,
  runAndFieldGaps,
  sameOwnFields,
  spanningRecords,
  withFieldResult,
  zeroWidthLeavesAt,
} from "./leaves";
import {
  childrenOf,
  contentWidth,
  inlineWidth,
  isInlineContainer,
  isRemovedRevision,
  runWidth,
  withChildren,
} from "./offsets";
import { applyFormattingPatch, priorValues } from "./patch";
import { mergeRunContent, runsMergeable } from "./runMerge";
import { identitySlots } from "./slots";
import {
  EMPTY_PROPERTY_SETS,
  type EmptyPropertySet,
  type FormattingPatch,
  INHERIT_RUN_PROPS,
  type InlineSlice,
  type InsertedRunProps,
  type NewIds,
  type RunPropsPatch,
} from "./types";

/** A run with the property set it states, or none. */
const withRunFormatting = (
  run: Run,
  formatting: TextFormatting | undefined,
): Run => {
  const next: Run = { ...run };
  if (formatting === undefined) {
    delete next.formatting;
  } else {
    next.formatting = formatting;
  }
  return next;
};

const withRunContent = (run: Run, content: RunContent[]): Run => ({
  ...run,
  content,
});

/** Two property sets state the same thing; an absent set states nothing. */
export const sameRunFormatting = (
  left: TextFormatting | undefined,
  right: TextFormatting | undefined,
): boolean => structurallyEqual(left ?? {}, right ?? {});

/** How an inverse spells a property set it gives back: absent, or an empty set. */
export const emptySetSpelling = (
  formatting: object | undefined,
): EmptyPropertySet =>
  formatting !== undefined && Object.keys(formatting).length === 0
    ? EMPTY_PROPERTY_SETS.KEEP
    : EMPTY_PROPERTY_SETS.OMIT;

/** A patched property set, spelled as `whenEmpty` says once it has no keys left. */
export const patchedSet = <Formatting extends object>(
  base: Formatting | undefined,
  patch: FormattingPatch<Formatting>,
  whenEmpty: EmptyPropertySet | undefined,
): Partial<Formatting> | undefined =>
  applyFormattingPatch(base, patch) ??
  (whenEmpty === EMPTY_PROPERTY_SETS.KEEP ? {} : undefined);

const newTextRun = (
  text: string,
  formatting: TextFormatting | undefined,
): Run => {
  const content: RunContent[] = [{ type: "text", text }];
  return formatting === undefined || Object.keys(formatting).length === 0
    ? { type: "run", content }
    : { type: "run", formatting, content };
};

// ---------------------------------------------------------------------------
// Delete and insert
// ---------------------------------------------------------------------------

/**
 * Remove the leaves between two gaps. A record the range passes through keeps
 * its two ends as one record; one left with nothing goes. Returns the new
 * content and the slice removed, with its cut ends.
 */
export const deleteBetween = (
  items: readonly ParagraphContent[],
  from: Gap,
  to: Gap,
): { content: ParagraphContent[]; removed: InlineSlice } => {
  const gaps = [from, to];
  const [before = [], middle = [], after = []] = partitionContent(items, gaps);
  const across = spanningRecords(items, gaps, 0, 2).length;
  const content =
    mergeLists(before, after, across) ??
    panic("The two ends of a cut record always merge.");
  return {
    content: asParagraphContent(content),
    removed: {
      content: asParagraphContent(middle),
      openStart: spanningRecords(items, gaps, 0, 1).length,
      openEnd: spanningRecords(items, gaps, 1, 2).length,
    },
  };
};

/** A slice between the two halves of cut content, its open ends merged with them. */
const sliceBetween = (
  before: readonly InlineNode[],
  after: readonly InlineNode[],
  slice: InlineSlice,
): ParagraphContent[] | undefined => {
  const withStart = mergeLists(before, slice.content, slice.openStart, {
    mode: "exact",
    fields: "source",
  });
  // An open end continues the record it meets, so that record's ids stand.
  const whole =
    withStart === undefined
      ? undefined
      : mergeLists(withStart, after, slice.openEnd, {
          mode: "exact",
          identity: "second",
          fields: "source",
        });
  return whole === undefined ? undefined : asParagraphContent(whole);
};

/**
 * Cut the content at a gap and put a slice in, merging its open ends with the
 * halves; `undefined` when an open end does not match the record it meets.
 */
export const insertSliceAt = (
  items: readonly ParagraphContent[],
  at: Gap,
  slice: InlineSlice,
): ParagraphContent[] | undefined => {
  const [before = [], after = []] = partitionContent(items, [at]);
  return sliceBetween(before, after, slice);
};

export type SliceAfterDeletion = {
  content: ParagraphContent[];
  /** How many levels deep the slice's start continues the struck record's piece. */
  join: number;
};

/** The records `levels` down a list's edge: its last ones, or with `"first"` its first. */
const edgeAt = (
  list: readonly InlineNode[],
  levels: number,
  edge: "first" | "last",
): InlineNode | undefined => {
  let node = edge === "first" ? list.at(0) : list.at(-1);
  for (let level = 0; level < levels && node !== undefined; level += 1) {
    const children = childNodes(node);
    node = edge === "first" ? children?.at(0) : children?.at(-1);
  }
  return node;
};

/** `list` with the record `levels` down its last edge replaced. */
const withLastAt = (
  list: readonly InlineNode[],
  levels: number,
  node: InlineNode,
): InlineNode[] => {
  const last = list.at(-1) ?? panic("A list edge holds a record.");
  return [
    ...list.slice(0, -1),
    levels === 0
      ? node
      : rebuildNode(
          last,
          withLastAt(
            childNodes(last) ?? panic("A list edge record has children."),
            levels - 1,
            node,
          ),
        ),
  ];
};

export type InsertSliceAfterDeletionOptions = {
  items: readonly ParagraphContent[];
  at: Gap;
  slice: InlineSlice;
  /** Editor text: its plain runs merge with the alike runs they meet. */
  mergesPlainRuns: boolean;
};

/**
 * A tracked insertion's slice put in where its open start continues a record
 * whose piece ends a pending deletion just before the gap, as a tracked
 * replacement follows the text it struck inside a hyperlink, which holds no
 * tracked change. The levels inside the deletion are closed: the slice's
 * records there stand as new pieces of that record beside the deletion, and
 * `join` says how deep they continue it (editor text continuing its plain
 * run too). Removing a deletion holding the one piece joins the piece it was
 * cut from before it with them as deep. `undefined` when no such deletion
 * stands at the gap or the slice does not fit.
 */
export const insertSliceAfterDeletion = ({
  items,
  at,
  slice,
  mergesPlainRuns,
}: InsertSliceAfterDeletionOptions): SliceAfterDeletion | undefined => {
  const [before = [], after = []] = partitionContent(items, [at]);
  for (let outer = slice.openStart - 1; outer >= 0; outer -= 1) {
    const deletion = edgeAt(before, outer, "last");
    if (deletion?.type !== "deletion" || deletion.resolutionJoins === undefined)
      continue;
    const closed = slice.openStart - outer;
    // The slice's first records at the closed levels continue the
    // deletion's last ones.
    let held = edgeAt(deletion.content, 0, "last");
    let continuing = edgeAt(slice.content, outer, "first");
    for (let level = 0; level < closed; level += 1) {
      if (
        held === undefined ||
        continuing === undefined ||
        !sameOwnFields(held, continuing)
      )
        return undefined;
      held = childNodes(held)?.at(-1);
      continuing = childNodes(continuing)?.at(0);
    }
    const join =
      mergesPlainRuns &&
      held?.type === "run" &&
      continuing?.type === "run" &&
      runsMergeable(held, continuing)
        ? closed + alikeDepth(held, continuing)
        : closed;
    const joins = deletion.resolutionJoins;
    const remove =
      deletion.content.length === 1
        ? Math.max(joins.remove, Math.min(join, joins.before))
        : joins.remove;
    const content = sliceBetween(
      remove === joins.remove
        ? before
        : withLastAt(before, outer, {
            ...deletion,
            resolutionJoins: { ...joins, remove },
          }),
      after,
      { ...slice, openStart: outer },
    );
    return content === undefined ? undefined : { content, join };
  }
  return undefined;
};

/** The gap after inserted content: its trailing zero-width leaves come before it. */
export const gapAfterInserted = (
  at: Gap,
  inserted: readonly ParagraphContent[],
): Gap => {
  const width = contentWidth(inserted);
  const trailing = zeroWidthLeavesAt(inserted, width).length;
  return {
    offset: at.offset + width,
    zeroWidthBefore: width === 0 ? at.zeroWidthBefore + trailing : trailing,
  };
};

/**
 * What undoes an insertion: removing the inserted leaves, then merging the
 * records the insertion cut back to how `before` had them, `join` levels
 * below the ones still running across the gap. `undefined` when the
 * insertion merged records that were separate before it: no deletion could
 * tell them apart again, so such an insertion is refused.
 */
export const insertionInverse = (
  before: readonly ParagraphContent[],
  after: readonly ParagraphContent[],
  start: Gap,
  end: Gap,
): { removed: InlineSlice; join: number } | undefined => {
  const { content: restored, removed } = deleteBetween(after, start, end);
  const cut = spanningRecords(before, [start], 0, 1).length;
  const across = spanningRecords(restored, [start], 0, 1).length;
  return across > cut ? undefined : { removed, join: cut - across };
};

// ---------------------------------------------------------------------------
// Split and join inline records
// ---------------------------------------------------------------------------

/** Cut the innermost `depth` records running across a gap in two; `undefined` when fewer do. */
export const splitAt = (
  items: readonly ParagraphContent[],
  at: Gap,
  depth: number,
): ParagraphContent[] | undefined => {
  const spine = spanningRecords(items, [at], 0, 1);
  if (depth > spine.length) {
    return undefined;
  }
  const [before = [], after = []] = partitionContent(items, [at]);
  const content =
    mergeLists(before, after, spine.length - depth) ??
    panic("The two ends of a cut record always merge.");
  return asParagraphContent(content);
};

/**
 * A merge's result and the ids it retired: the second record's ids of each
 * pair merged, outermost first, in the order a cut recreating them takes
 * new ids.
 */
export type Joined =
  | { kind: "joined"; content: ParagraphContent[]; retired: NewIds }
  | { kind: "notAlike" }
  | { kind: "sharedId" };

/** Two sets of new ids, each space's in order: `first`'s then `second`'s. */
export const concatIds = (first: NewIds, second: NewIds): NewIds => {
  const revision = [...(first.revision ?? []), ...(second.revision ?? [])];
  const control = [...(first.control ?? []), ...(second.control ?? [])];
  return {
    ...(revision.length > 0 ? { revision } : {}),
    ...(control.length > 0 ? { control } : {}),
  };
};

/** Whether a set of new ids names any. */
export const namesIds = (ids: NewIds): boolean =>
  (ids.revision?.length ?? 0) > 0 || (ids.control?.length ?? 0) > 0;

/**
 * Merge `left` and `right`, `depth` levels, retiring ids from level `from`
 * down. Two records carrying the same id cannot be merged: a cut could not
 * give them back two.
 */
const mergeRetiring = (
  left: readonly InlineNode[],
  right: readonly InlineNode[],
  depth: number,
  from: number,
): Joined => {
  const retired: { revision: number[]; control: number[] } = {
    revision: [],
    control: [],
  };
  let shared = false;
  const content = mergeLists(left, right, depth, {
    mode: "exact",
    onMerge: (first, second, level) => {
      if (level < from) return;
      const kept = identitySlots(first);
      for (const [index, slot] of identitySlots(second).entries()) {
        shared ||= kept[index]?.id === slot.id;
        retired[slot.space].push(slot.id);
      }
    },
  });
  if (content === undefined) return { kind: "notAlike" };
  if (shared) return { kind: "sharedId" };
  return {
    kind: "joined",
    content: asParagraphContent(content),
    retired: concatIds({}, retired),
  };
};

/** Merge the records meeting at a gap, `depth` levels below the ones already running across it. */
export const joinAt = (
  items: readonly ParagraphContent[],
  at: Gap,
  depth: number,
): Joined => {
  const across = spanningRecords(items, [at], 0, 1).length;
  const [before = [], after = []] = partitionContent(items, [at]);
  return mergeRetiring(before, after, across + depth, across + 1);
};

/** A split paragraph's two halves and the records the cut ran through. */
export const cutAt = (
  items: readonly ParagraphContent[],
  at: Gap,
): {
  before: ParagraphContent[];
  after: ParagraphContent[];
  through: InlineNode[];
} => {
  const [before = [], after = []] = partitionContent(items, [at]);
  return {
    before: asParagraphContent(before),
    after: asParagraphContent(after),
    through: spanningRecords(items, [at], 0, 1),
  };
};

/** Join paragraph content: plain-run seam at zero depth, explicit record levels otherwise. */
export const joinContent = (
  first: readonly ParagraphContent[],
  second: readonly ParagraphContent[],
  depth: number,
): Joined =>
  depth === 0
    ? { kind: "joined", content: joinParagraphSeam(first, second), retired: {} }
    : mergeRetiring(first, second, depth, 1);

/** Merge only plain runs meeting at a removed paragraph boundary. */
export const joinParagraphSeam = (
  first: readonly ParagraphContent[],
  second: readonly ParagraphContent[],
): ParagraphContent[] => {
  const left = first.at(-1);
  const right = second.at(0);
  if (
    left?.type !== "run" ||
    right?.type !== "run" ||
    !runsMergeable(left, right)
  )
    return [...first, ...second];
  return [
    ...first.slice(0, -1),
    { ...left, content: mergeRunContent(left.content, right.content) },
    ...second.slice(1),
  ];
};

// ---------------------------------------------------------------------------
// Insert text
// ---------------------------------------------------------------------------

/** The run inserted text joins, with its content split where the text goes. */
type InsertionHost = {
  /** Child indices from the list down to the run. */
  path: readonly number[];
  run: Run;
  seam: "withinText" | "betweenLeaves";
  left: RunContent[];
  right: RunContent[];
};

const insideRemovedRevision = (place: LeafPlace): boolean =>
  place.ancestors.some(
    (ancestor) => isParagraphContent(ancestor) && isRemovedRevision(ancestor),
  );

type HostOfOptions = {
  place: LeafPlace;
  seam: InsertionHost["seam"];
  split: (
    content: readonly RunContent[],
    index: number,
  ) => [RunContent[], RunContent[]];
};
/**
 * The run holding a leaf, its content split by `split` at the leaf's index;
 * `undefined` when the leaf is no run content or lies inside tracked-deleted
 * or moved-away content.
 */
const hostOf = ({
  place,
  seam,
  split,
}: HostOfOptions): InsertionHost | undefined => {
  const run = place.ancestors.at(-1);
  const index = place.path.at(-1);
  if (
    run?.type !== "run" ||
    index === undefined ||
    insideRemovedRevision(place)
  ) {
    return undefined;
  }
  const [left, right] = split(run.content, index);
  return { path: place.path.slice(0, -1), run, seam, left, right };
};

/**
 * The run inserted text at a gap joins: the one holding the leaf the gap
 * follows, else the one holding the leaf after the gap, skipping runs inside
 * tracked deletions and moved-away content. Every leaf counts, zero-width ones
 * of each kind included, so text after a run that holds only a note's own mark
 * joins that run, and text never moves to the other side of a zero-width leaf
 * the gap names.
 */
const insertionHost = (
  places: readonly LeafPlace[],
  gap: Gap,
): InsertionHost | undefined => {
  const inside = places.find(
    ({ node, before, after }) =>
      node.type === "text" &&
      before.offset < gap.offset &&
      gap.offset < after.offset,
  );
  if (inside !== undefined) {
    const cut = gap.offset - inside.before.offset;
    return hostOf({
      place: inside,
      seam: "withinText",
      split: (content, index) => {
        const node = content[index];
        if (node?.type !== "text") {
          return panic("A text leaf is the run's text node at its index.");
        }
        return [
          [
            ...content.slice(0, index),
            { ...node, text: node.text.slice(0, cut) },
          ],
          [
            { ...node, text: node.text.slice(cut) },
            ...content.slice(index + 1),
          ],
        ];
      },
    });
  }
  const before = places.find(({ after }) => compareGaps(after, gap) === 0);
  const host =
    before === undefined
      ? undefined
      : hostOf({
          place: before,
          seam: "betweenLeaves",
          split: (content, index) => [
            content.slice(0, index + 1),
            content.slice(index + 1),
          ],
        });
  if (host !== undefined) {
    return host;
  }
  const after = places.find(
    ({ before: start }) => compareGaps(start, gap) === 0,
  );
  return after === undefined
    ? undefined
    : hostOf({
        place: after,
        seam: "betweenLeaves",
        split: (content, index) => [
          content.slice(0, index),
          content.slice(index),
        ],
      });
};

/** Replace the child at `path` with `replacement`. */
const replaceAtPath = (
  items: readonly ParagraphContent[],
  path: readonly number[],
  replacement: readonly ParagraphContent[],
): ParagraphContent[] => {
  const [index, ...rest] = path;
  if (index === undefined) {
    return [...replacement];
  }
  const out = [...items];
  if (rest.length === 0) {
    out.splice(index, 1, ...replacement);
    return out;
  }
  const item = items[index];
  if (item === undefined || !isInlineContainer(item)) {
    return panic(`Inline path step ${index} does not name a container.`);
  }
  out[index] = withChildren(
    item,
    replaceAtPath(childrenOf(item), rest, replacement),
  );
  return out;
};

type WithTextBetweenOptions = {
  left: readonly RunContent[];
  text: string;
  right: readonly RunContent[];
  seam: InsertionHost["seam"];
};
/**
 * Run content with text between two parts, joining the text node that ends
 * the first or else the one that starts the second. An empty text node is a
 * zero-width child of its own and is left as it is.
 */
const withTextBetween = ({
  left,
  text,
  right,
  seam,
}: WithTextBetweenOptions): RunContent[] => {
  const last = left.at(-1);
  const first = right.at(0);
  if (seam === "withinText") {
    if (last?.type !== "text" || first?.type !== "text")
      return panic("An interior text split has text on both sides.");
    return [
      ...left.slice(0, -1),
      { ...last, text: last.text + text + first.text },
      ...right.slice(1),
    ];
  }
  if (last?.type === "text" && last.text !== "") {
    return [
      ...left.slice(0, -1),
      { ...last, text: last.text + text },
      ...right,
    ];
  }
  if (first?.type === "text" && first.text !== "") {
    return [...left, { ...first, text: text + first.text }, ...right.slice(1)];
  }
  return [...left, { type: "text", text }, ...right];
};

type InsertRunAtGapOptions = {
  items: readonly ParagraphContent[];
  places: readonly LeafPlace[];
  depth: number;
  gap: Gap;
  run: Run;
};
/**
 * Put a new run at a gap that no run borders; `undefined` when the gap is
 * inside tracked-deleted or moved-away content. `places` are the leaves of
 * `items`, their paths `depth` steps below the paragraph.
 */
const insertRunAtGap = ({
  items,
  places,
  depth,
  gap,
  run,
}: InsertRunAtGapOptions): ParagraphContent[] | undefined => {
  // The first record holding a leaf past the gap: the run goes before it,
  // or inside it when it holds a leaf before the gap too.
  const next = places.find(({ after }) => compareGaps(after, gap) > 0);
  const insertAt =
    next === undefined
      ? items.length
      : (next.path[depth] ??
        panic("A leaf lies below the list it is listed for."));
  const around = places.some(
    ({ path, before }) =>
      path[depth] === insertAt && compareGaps(before, gap) < 0,
  );
  if (!around) {
    const out = [...items];
    out.splice(insertAt, 0, run);
    return out;
  }
  const item = items[insertAt];
  if (item === undefined || !isInlineContainer(item)) {
    return panic("A gap with no run beside it lies inside no run.");
  }
  if (isRemovedRevision(item)) {
    return undefined;
  }
  const children = insertRunAtGap({
    items: childrenOf(item),
    places: places.filter(({ path }) => path[depth] === insertAt),
    depth: depth + 1,
    gap,
    run,
  });
  if (children === undefined) {
    return undefined;
  }
  const out = [...items];
  out[insertAt] = withChildren(item, children);
  return out;
};

type InsertTextInContentOptions = {
  items: readonly ParagraphContent[];
  gap: Gap;
  text: string;
  runProps: InsertedRunProps;
};

/**
 * Insert text at a gap. Inside tracked-deleted or moved-away content that no
 * other run borders, the text is the closed run a slice would insert there:
 * it cuts the record and stands between its pieces.
 */
export const insertTextInContent = ({
  items,
  gap,
  text,
  runProps,
}: InsertTextInContentOptions): ParagraphContent[] => {
  const places = leafPlaces(items);
  const host = insertionHost(places, gap);
  const formatting = runProps === INHERIT_RUN_PROPS ? undefined : runProps;
  if (host === undefined) {
    const run = newTextRun(text, formatting);
    return (
      insertRunAtGap({ items, places, depth: 0, gap, run }) ??
      insertSliceAt(items, gap, {
        content: [run],
        openStart: 0,
        openEnd: 0,
      }) ??
      panic("A closed slice fits any gap.")
    );
  }
  if (
    formatting === undefined ||
    sameRunFormatting(formatting, host.run.formatting)
  ) {
    return replaceAtPath(items, host.path, [
      withRunContent(
        host.run,
        withTextBetween({
          left: host.left,
          text,
          right: host.right,
          seam: host.seam,
        }),
      ),
    ]);
  }
  const replacement: Run[] = [];
  if (host.left.length > 0)
    replacement.push(withRunContent(host.run, host.left));
  replacement.push(newTextRun(text, formatting));
  if (host.right.length > 0) {
    replacement.push(withRunContent(host.run, host.right));
  }
  return replaceAtPath(items, host.path, replacement);
};

// ---------------------------------------------------------------------------
// Run properties
// ---------------------------------------------------------------------------

/** A run a patch changed, given what else the patch records on it, from the run it was. */
type RunBoundaryJoin = NonNullable<RunPropertyChange["boundaryJoins"]>[number];

type RunDecorationOptions = {
  patched: Run;
  previous: Run;
  boundaryJoins: readonly RunBoundaryJoin[];
};

export type RunDecoration = (options: RunDecorationOptions) => Run;

type PatchRunsInOptions = {
  nodes: readonly InlineNode[];
  patch: RunPropsPatch;
  whenEmpty: EmptyPropertySet | undefined;
  prior: Map<Run, TextFormatting | undefined>;
  /** Result-less fields the patch changed, with their formatting before it. */
  priorFields: Map<ComplexField, TextFormatting | undefined>;
  decorate: RunDecoration | undefined;
  boundaries: ReadonlyMap<Run, readonly RunBoundaryJoin[]>;
};

/**
 * Whether a run property patch reaches a run inside its range: one with
 * units, or one holding a note's own reference mark, which takes no offset but
 * shows the note's number in the run's properties.
 */
const patchReaches = (run: Run): boolean =>
  runWidth(run) > 0 ||
  run.content.some((content) => content.type === "noteMarker");

/**
 * A field inside a patch's range: the runs of its displayed result take the
 * patch, its instruction keeps its own. A complex field without a result
 * shows its own formatting, which only a direct patch changes: a tracked one
 * has no run to record the change on.
 */
const patchFieldIn = (
  field: Extract<InlineNode, { type: "simpleField" | "complexField" }>,
  options: Omit<PatchRunsInOptions, "nodes">,
): InlineNode => {
  const result = fieldResultOf(field) ?? [];
  if (field.type === "complexField" && result.length === 0) {
    if (options.decorate !== undefined) return field;
    const formatting = patchedSet(
      field.formatting,
      options.patch,
      options.whenEmpty,
    );
    if (sameRunFormatting(formatting, field.formatting)) return field;
    const next: ComplexField = { ...field };
    if (formatting === undefined) delete next.formatting;
    else next.formatting = formatting;
    options.priorFields.set(next, field.formatting);
    return next;
  }
  const next = patchRunsIn({ ...options, nodes: result });
  return next.every((child, index) => child === result[index])
    ? field
    : withFieldResult(field, next);
};

const patchRunsIn = ({
  nodes,
  patch,
  whenEmpty,
  prior,
  priorFields,
  decorate,
  boundaries,
}: PatchRunsInOptions): InlineNode[] => {
  const out: InlineNode[] = [];
  for (const node of nodes) {
    if (node.type === "simpleField" || node.type === "complexField") {
      out.push(
        patchFieldIn(node, {
          patch,
          whenEmpty,
          prior,
          priorFields,
          decorate,
          boundaries,
        }),
      );
      continue;
    }
    if (node.type === "run") {
      const formatting = patchedSet(node.formatting, patch, whenEmpty);
      if (
        !patchReaches(node) ||
        sameRunFormatting(formatting, node.formatting)
      ) {
        out.push(node);
        continue;
      }
      const patchedRun = withRunFormatting(node, formatting);
      const boundaryJoins = boundaries.get(node);
      if (boundaryJoins === undefined)
        panic("A changed run has no boundary provenance.");
      const run =
        decorate === undefined
          ? patchedRun
          : decorate({ patched: patchedRun, previous: node, boundaryJoins });
      prior.set(run, node.formatting);
      out.push(run);
      continue;
    }
    if (isParagraphContent(node) && isInlineContainer(node)) {
      const children = childrenOf(node);
      const next = patchRunsIn({
        nodes: children,
        patch,
        whenEmpty,
        prior,
        priorFields,
        decorate,
        boundaries,
      });
      const same = next.every((child, index) => child === children[index]);
      out.push(same ? node : withChildren(node, asParagraphContent(next)));
      continue;
    }
    out.push(node);
  }
  return out;
};

/** The runs a patch over these records reaches: the walk {@link patchRunsIn} takes. */
const collectRuns = (nodes: readonly InlineNode[], out: Run[]): void => {
  for (const node of nodes) {
    if (node.type === "run") {
      if (patchReaches(node)) out.push(node);
      continue;
    }
    const result = fieldResultOf(node);
    if (result !== undefined) {
      collectRuns(result, out);
      continue;
    }
    if (isParagraphContent(node) && isInlineContainer(node)) {
      collectRuns(childrenOf(node), out);
    }
  }
};

/** The runs a patch between two gaps reaches, cut at the gaps: those with units there. */
export const runsBetween = (
  items: readonly ParagraphContent[],
  from: Gap,
  to: Gap,
): Run[] => {
  const [, middle = []] = partitionContent(items, [from, to]);
  const out: Run[] = [];
  collectRuns(middle, out);
  return out;
};

/** What restores one run or field a patch went over. */
type RestoredValues =
  | "untouched"
  | "inexpressible"
  | { restore: RunPropsPatch; spelling: EmptyPropertySet };

const restoredValuesOf = (
  previous: TextFormatting | undefined,
  patch: RunPropsPatch,
): RestoredValues => ({
  restore: priorValues(previous, patch),
  spelling: emptySetSpelling(previous),
});

/**
 * The values that give a run or field back what a patch replaced: a field's
 * when every run of its result changed from the same values, `inexpressible`
 * when they did not, as one patch over its unit reaches them all.
 */
const restoredValues = ({
  node,
  patch,
  prior,
  priorFields,
}: {
  node: InlineNode;
  patch: RunPropsPatch;
  prior: ReadonlyMap<Run, TextFormatting | undefined>;
  priorFields: ReadonlyMap<ComplexField, TextFormatting | undefined>;
}): RestoredValues => {
  if (node.type === "run")
    return prior.has(node)
      ? restoredValuesOf(prior.get(node), patch)
      : "untouched";
  if (node.type === "complexField" && priorFields.has(node))
    return restoredValuesOf(priorFields.get(node), patch);
  const reached: Run[] = [];
  collectRuns(fieldResultOf(node) ?? [], reached);
  const changed = reached.filter((run) => prior.has(run));
  if (changed.length === 0) return "untouched";
  if (changed.length < reached.length) return "inexpressible";
  const [first, ...rest] = changed.map((run) =>
    restoredValuesOf(prior.get(run), patch),
  );
  if (first === undefined) return "untouched";
  return rest.every((values) => structurallyEqual(values, first))
    ? first
    : "inexpressible";
};

/** A patch over a stretch of runs, the shape of a `setRunProps` operation. */
export type RunPatchSpan = {
  from: Gap;
  to: Gap;
  patch: RunPropsPatch;
  whenEmpty: EmptyPropertySet;
};

/**
 * Patch the run properties of every run between two gaps, cutting runs at the
 * gaps. A run the patch leaves as it was is not cut. `undefined` when no run
 * changes.
 *
 * `restoring` gives the changed runs back the values the patch replaced, one
 * patch per stretch of adjacent runs that had the same values. A run the
 * patch left alone ends a stretch, so a restoring patch never reaches it.
 *
 * `decorate` adds to each changed run what a tracked patch records on it.
 *
 * A field in the range takes the patch on the runs of its result. Its one
 * unit restores as one stretch only when the patch changed all of those runs
 * from the same values; otherwise `restoring` is `undefined`, and only the
 * paragraph as it was restores it.
 */
export const patchRunsBetween = (
  items: readonly ParagraphContent[],
  from: Gap,
  to: Gap,
  patch: RunPropsPatch,
  whenEmpty: EmptyPropertySet | undefined,
  decorate?: RunDecoration,
):
  | { content: ParagraphContent[]; restoring: RunPatchSpan[] | undefined }
  | undefined => {
  const gaps = [from, to];
  const [before = [], middle = [], after = []] = partitionContent(items, gaps);
  const prior = new Map<Run, TextFormatting | undefined>();
  const priorFields = new Map<ComplexField, TextFormatting | undefined>();
  const middleRuns: Run[] = [];
  collectRuns(middle, middleRuns);
  const cutsBefore = spanningRecords(items, gaps, 0, 1).some(
    (node) => node.type === "run",
  );
  const cutsAfter = spanningRecords(items, gaps, 1, 2).some(
    (node) => node.type === "run",
  );
  const firstRun = middleRuns.at(0);
  const lastRun = middleRuns.at(-1);
  const boundaries = new Map<Run, readonly RunBoundaryJoin[]>();
  for (const run of middleRuns) {
    const joins: RunBoundaryJoin[] = [];
    if (cutsBefore && run === firstRun) joins.push("before");
    if (cutsAfter && run === lastRun) joins.push("after");
    boundaries.set(run, joins);
  }
  const patchedMiddle = patchRunsIn({
    nodes: middle,
    patch,
    whenEmpty,
    prior,
    priorFields,
    decorate,
    boundaries,
  });
  if (prior.size === 0 && priorFields.size === 0) {
    return undefined;
  }
  // A cut run the patch changed stays cut; containers and unchanged runs merge back.
  const alike = { mode: "asFarAsAlike" } as const;
  const head = mergeLists(
    before,
    patchedMiddle,
    spanningRecords(items, gaps, 0, 1).length,
    alike,
  );
  const whole = mergeLists(
    head ?? [],
    after,
    spanningRecords(items, gaps, 1, 2).length,
    alike,
  );
  const content = asParagraphContent(whole ?? []);

  const restoring: (RunPatchSpan & { key: string })[] = [];
  let stretchOpen = false;
  for (const { node, before: start, after: end } of runAndFieldGaps(content)) {
    const values = restoredValues({ node, patch, prior, priorFields });
    if (values === "inexpressible") return { content, restoring: undefined };
    if (values === "untouched") {
      if (isParagraphContent(node) && inlineWidth(node) > 0)
        stretchOpen = false;
      continue;
    }
    const { restore, spelling } = values;
    const key = JSON.stringify([restore, spelling]);
    const last = restoring.at(-1);
    if (stretchOpen && last !== undefined && last.key === key) {
      last.to = end;
    } else {
      restoring.push({
        from: start,
        to: end,
        patch: restore,
        whenEmpty: spelling,
        key,
      });
    }
    stretchOpen = true;
  }
  return {
    content,
    restoring: restoring.map(
      ({ from: start, to: end, patch: restore, whenEmpty: spelling }) => ({
        from: start,
        to: end,
        patch: restore,
        whenEmpty: spelling,
      }),
    ),
  };
};
