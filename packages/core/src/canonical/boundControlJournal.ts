/**
 * Which bound controls a session changed, and in what order. A store node
 * holds one value however many controls show it, so a save needs to know the
 * control changed last.
 */
import {
  type BoundControl,
  type BoundControlChanges,
  boundControlsIn,
  boundControlStories,
  boundControlText,
} from "../docx/boundControls";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";
import type { BlockContent, Document } from "../types/document";
import type { CanonicalOrigin } from "./canonicalSession";

const NO_CONTROLS: readonly BoundControl[] = [];

/** A block is never changed in place, so its controls are read once. */
const controlsByBlock = new WeakMap<BlockContent, readonly BoundControl[]>();

const controlsOfBlock = (block: BlockContent): readonly BoundControl[] => {
  const known = controlsByBlock.get(block);
  if (known !== undefined) return known;
  const found = boundControlsIn([block]);
  const controls = found.length === 0 ? NO_CONTROLS : found;
  controlsByBlock.set(block, controls);
  return controls;
};

const controlsOf = (blocks: readonly BlockContent[]): BoundControl[] =>
  blocks.flatMap(controlsOfBlock);

const controlsInStories = (document: Document): BoundControl[] =>
  boundControlStories(document).flatMap(controlsOf);

type ChangedBlocks = { before: BlockContent[]; after: BlockContent[] };

/** What stands between the blocks two lists start and end with in common. */
const changedBlocks = (
  before: readonly BlockContent[],
  after: readonly BlockContent[],
): ChangedBlocks => {
  const shorter = Math.min(before.length, after.length);
  let start = 0;
  while (start < shorter && before[start] === after[start]) start += 1;
  let end = 0;
  while (
    end < shorter - start &&
    before[before.length - 1 - end] === after[after.length - 1 - end]
  )
    end += 1;
  return {
    before: before.slice(start, before.length - end),
    after: after.slice(start, after.length - end),
  };
};

/** The changed blocks of every story, gathered so a move between stories is seen whole. */
const changesBetween = (before: Document, after: Document): ChangedBlocks => {
  const earlier = boundControlStories(before);
  const later = boundControlStories(after);
  const changes: ChangedBlocks = { before: [], after: [] };
  for (
    let index = 0;
    index < Math.max(earlier.length, later.length);
    index += 1
  ) {
    const from = earlier[index] ?? [];
    const to = later[index] ?? [];
    if (from === to) continue;
    const changed = changedBlocks(from, to);
    changes.before.push(...changed.before);
    changes.after.push(...changed.after);
  }
  return changes;
};

type JournalState = {
  changes: number;
  /** Each text a control has held since it first changed, and when it came to. */
  texts: Map<number, Map<string, number>>;
  changedAt: Map<number, number>;
  bindings: Map<number, string>;
  cut: Set<number>;
};

export class BoundControlJournal {
  private readonly opened: Document;
  private readonly state: JournalState;

  /** A journal for a session on `opened`, or `undefined` when it has no stores. */
  static open(
    opened: Document,
    from?: BoundControlJournal,
  ): BoundControlJournal | undefined {
    for (const { type } of opened.package.relationships?.values() ?? [])
      if (type === RELATIONSHIP_TYPES.customXml)
        return new BoundControlJournal(opened, from);
    return undefined;
  }

  private constructor(opened: Document, from?: BoundControlJournal) {
    this.opened = opened;
    this.state = from
      ? structuredClone(from.state)
      : {
          changes: 0,
          texts: new Map(),
          changedAt: new Map(),
          bindings: new Map(),
          cut: new Set(),
        };
  }

  /** Record what one committed edit changed. */
  record(before: Document, after: Document, origin: CanonicalOrigin): void {
    const changed = changesBetween(before, after);
    const later = controlsOf(changed.after);
    if (later.length === 0) return;
    const { state } = this;
    const { texts, changedAt, bindings, cut } = state;
    const earlier = new Map(
      controlsOf(changed.before).map((control) => [control.id, control]),
    );
    for (const control of later) {
      const { id } = control;
      const prior = earlier.get(id);
      if (prior?.control === control.control) continue;
      const text = boundControlText(control.control);
      if (prior === undefined) {
        const isOpened = controlsInStories(this.opened).some(
          (other) => other.id === id,
        );
        if (texts.has(id) || isOpened) continue;
        // A copy shows what its source shows; a piece of a control does not.
        const isCopy = controlsInStories(before).some(
          (other) =>
            other.binding === control.binding &&
            boundControlText(other.control) === text,
        );
        if (!isCopy) {
          cut.add(id);
          bindings.set(id, control.binding);
        }
        continue;
      }
      bindings.set(id, control.binding);
      const earlierText = boundControlText(prior.control);
      if (earlierText === text) continue;
      const held = texts.get(id) ?? new Map<string, number>();
      if (!held.has(earlierText)) held.set(earlierText, 0);
      // Undo brings back a text with the place in the order it had.
      const at =
        origin === "undo" || origin === "redo" ? held.get(text) : undefined;
      if (at === undefined) state.changes += 1;
      held.set(text, at ?? state.changes);
      texts.set(id, held);
      changedAt.set(id, at ?? state.changes);
    }
  }

  /** What a save writes for the changes recorded, or `undefined` for none. */
  capture(): BoundControlChanges | undefined {
    const { changedAt, bindings, cut } = this.state;
    if (bindings.size === 0) return undefined;
    return {
      opened: this.opened,
      changedAt: new Map(changedAt),
      changedBindings: [...bindings.values()],
      cut: new Set(cut),
    };
  }
}
