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
  isShown,
  shownTextOf,
} from "../docx/boundControls";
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
  blocks.flatMap(controlsOfBlock).filter(isShown);

const controlsInStories = (document: Document): BoundControl[] =>
  boundControlStories(document).flatMap(controlsOf);

/** The controls a pending tracked deletion holds. */
const deletedControlsIn = (document: Document): BoundControl[] =>
  boundControlStories(document)
    .flat()
    .flatMap(controlsOfBlock)
    .filter((control) => !isShown(control));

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

/** A control and the key it had when the session first saw it. */
type KnownControl = BoundControl & { firstKey: string };

/**
 * Pairs the controls without a `w:id` of one signature across an edit, in
 * document order: which of `more` each of `fewer` is. Where the edit added or
 * removed some, the text each shows tells which stayed.
 */
const placesIn = (
  fewer: readonly BoundControl[],
  more: readonly BoundControl[],
): number[] => {
  const extra = more.length - fewer.length;
  if (extra === 0) return fewer.map((_, index) => index);
  let next = 0;
  return fewer.map((control, index) => {
    const text = shownTextOf(control);
    const place = more
      .slice(next, index + extra + 1)
      .findIndex((other) => shownTextOf(other) === text);
    const found = next + Math.max(place, 0);
    next = found + 1;
    return found;
  });
};

const bySignature = <Control extends BoundControl>(
  controls: readonly Control[],
): Map<string, Control[]> => {
  const groups = new Map<string, Control[]>();
  for (const control of controls) {
    if (control.signature === undefined) continue;
    const group = groups.get(control.signature);
    if (group === undefined) groups.set(control.signature, [control]);
    else group.push(control);
  }
  return groups;
};

type RemovedControl = Pick<
  BoundControl,
  "binding" | "access" | "suggestion"
> & { text: string };

type JournalState = {
  changes: number;
  /** Each text a control has held since it first changed, and when it came to. */
  texts: Map<string, Map<string, number>>;
  changedAt: Map<string, number>;
  bindings: Map<string, string>;
  /** The text each control added since came with, unless it states a new value. */
  addedTexts: Map<string, string>;
  /**
   * What each control showed at each edit that removed it, with `null` for
   * one that put it back: a control pasted after a cut can have its old id.
   * An undo takes the last off again.
   */
  removals: Map<string, (RemovedControl | null)[]>;
  cut: Set<string>;
  /** The first key of each control whose key is another one now. */
  firstKeys: Map<string, string>;
  /** Prompts that came with controls added since the document was opened. */
  addedPrompts: Set<string>;
};

export class BoundControlJournal {
  private readonly opened: Document;
  private readonly state: JournalState;
  private known:
    { texts: ReadonlyMap<string, string>; prompts: Set<string> } | undefined;

  /** A journal for a session on `opened`, going on from another's. */
  constructor(opened: Document, from?: BoundControlJournal) {
    this.opened = opened;
    this.state = from
      ? structuredClone(from.state)
      : {
          changes: 0,
          texts: new Map(),
          changedAt: new Map(),
          bindings: new Map(),
          addedTexts: new Map(),
          removals: new Map(),
          cut: new Set(),
          firstKeys: new Map(),
          addedPrompts: new Set(),
        };
  }

  /** The value of each control as opened, and every prompt, read once needed. */
  private openedTexts() {
    if (this.known === undefined) {
      const controls = controlsInStories(this.opened);
      const prompts = new Set([
        ...controls
          .filter(({ properties }) => properties[0].showingPlaceholder)
          .map(shownTextOf),
        ...this.state.addedPrompts,
      ]);
      this.known = {
        texts: new Map(
          controls.map((control) => [
            control.key,
            boundControlText(control, prompts),
          ]),
        ),
        prompts,
      };
    }
    return this.known;
  }

  private withFirstKeys(
    controls: readonly BoundControl[],
    firstKeys: ReadonlyMap<string, string> = this.state.firstKeys,
  ): KnownControl[] {
    return controls.map((control) => ({
      ...control,
      firstKey: firstKeys.get(control.key) ?? control.key,
    }));
  }

  /** The first key of each control an edit left, following those without a `w:id`. */
  private followed(
    stood: () => readonly KnownControl[],
    earlier: readonly KnownControl[],
    later: readonly BoundControl[],
  ): KnownControl[] {
    const { firstKeys } = this.state;
    const earlierAlike = bySignature(earlier);
    const found = new Map<BoundControl, string>();
    let taken: Set<string> | undefined;
    for (const [signature, alike] of bySignature(later)) {
      const known = earlierAlike.get(signature) ?? [];
      if (known.length < alike.length)
        for (const [index, place] of placesIn(known, alike).entries()) {
          const control = alike[place];
          const from = known[index];
          if (control && from) found.set(control, from.firstKey);
        }
      else
        for (const [index, place] of placesIn(alike, known).entries()) {
          const control = alike[index];
          const from = known[place];
          if (control && from) found.set(control, from.firstKey);
        }
      for (const control of alike) {
        if (found.has(control)) continue;
        taken ??= new Set(stood().map(({ firstKey }) => firstKey));
        let firstKey = firstKeys.get(control.key) ?? control.key;
        while (taken.has(firstKey)) firstKey += "+";
        taken.add(firstKey);
        found.set(control, firstKey);
      }
    }
    for (const [{ key }, firstKey] of found)
      if (key === firstKey) firstKeys.delete(key);
      else firstKeys.set(key, firstKey);
    return later.map((control) => ({
      ...control,
      firstKey: found.get(control) ?? control.key,
    }));
  }

  /** Record what one committed edit changed. */
  record(before: Document, after: Document, origin: CanonicalOrigin): void {
    const changed = changesBetween(before, after);
    const earlier = this.withFirstKeys(controlsOf(changed.before));
    const found = controlsOf(changed.after);
    if (earlier.length === 0 && found.length === 0) return;
    const { state } = this;
    const keysBefore = new Map(state.firstKeys);
    const stood = () =>
      this.withFirstKeys(controlsInStories(before), keysBefore);
    const later = this.followed(stood, earlier, found);
    const { bindings } = state;
    const { prompts } = this.openedTexts();
    const priors = new Map(
      earlier.map((control) => [control.firstKey, control]),
    );
    const left = new Set(later.map(({ firstKey }) => firstKey));
    for (const control of later) {
      const { firstKey } = control;
      const prior = priors.get(firstKey);
      if (prior === undefined) {
        this.recordAdded({
          control,
          before,
          stood,
          after,
          origin,
          priors,
          later,
        });
        continue;
      }
      if (
        prior.records.length === control.records.length &&
        prior.records.every((record, at) => record === control.records[at])
      )
        continue;
      bindings.set(firstKey, control.binding);
      this.recordText({
        firstKey,
        from: boundControlText(prior, prompts),
        to: boundControlText(control, prompts),
        origin,
      });
    }
    for (const control of earlier) {
      const { firstKey, binding, access, suggestion } = control;
      if (left.has(firstKey)) continue;
      // An undo takes back what added a control, and its value with it.
      if (origin === "undo") {
        state.removals.get(firstKey)?.pop();
        continue;
      }
      this.recordRemoval(firstKey, {
        binding,
        access,
        text: boundControlText(control, prompts),
        ...(suggestion && { suggestion }),
      });
    }
  }

  private recordRemoval(
    firstKey: string,
    removal: RemovedControl | null,
  ): void {
    const { removals } = this.state;
    const known = removals.get(firstKey);
    if (known === undefined) removals.set(firstKey, [removal]);
    else known.push(removal);
  }

  /** What each control no longer there showed last. */
  private removed(): [string, RemovedControl][] {
    return [...this.state.removals].flatMap(([firstKey, removals]) => {
      const last = removals.at(-1);
      return last ? [[firstKey, last]] : [];
    });
  }

  private recordText({
    firstKey,
    from,
    to,
    origin,
  }: {
    firstKey: string;
    from: string | undefined;
    to: string;
    origin: CanonicalOrigin;
  }): void {
    if (from === to) return;
    const { state } = this;
    const held = state.texts.get(firstKey) ?? new Map<string, number>();
    if (from !== undefined && !held.has(from)) held.set(from, 0);
    // Undo brings back a text with the place in the order it had.
    const at =
      origin === "undo" || origin === "redo" ? held.get(to) : undefined;
    if (at === undefined) state.changes += 1;
    held.set(to, at ?? state.changes);
    state.texts.set(firstKey, held);
    state.changedAt.set(firstKey, at ?? state.changes);
  }

  /**
   * Record a control the edit put in the document: one back again, one moved
   * or copied, one cut from another, or one with a value of its own.
   */
  private recordAdded({
    control,
    before,
    stood,
    after,
    origin,
    priors,
    later,
  }: {
    control: KnownControl;
    before: Document;
    /** Every control before the edit. */
    stood: () => readonly KnownControl[];
    after: Document;
    origin: CanonicalOrigin;
    priors: ReadonlyMap<string, KnownControl>;
    later: readonly KnownControl[];
  }): void {
    const { state } = this;
    const { removals, cut, bindings, addedTexts } = state;
    const { texts: openedTexts, prompts } = this.openedTexts();
    const { firstKey, binding } = control;
    const text = boundControlText(control, prompts);
    const isKnown =
      openedTexts.has(firstKey) ||
      state.texts.has(firstKey) ||
      addedTexts.has(firstKey) ||
      cut.has(firstKey);
    if (isKnown) {
      const from = removals.get(firstKey)?.at(-1)?.text;
      if (origin === "undo") removals.get(firstKey)?.pop();
      else this.recordRemoval(firstKey, null);
      if (from !== undefined)
        this.recordText({ firstKey, from, to: text, origin });
      return;
    }
    const isTwin = (other: KnownControl) =>
      other.binding === binding && other.firstKey !== firstKey;
    const twins = stood().filter(isTwin);
    const isCopy = [...twins, ...deletedControlsIn(before)].some(
      (other) =>
        other.binding === binding && boundControlText(other, prompts) === text,
    );
    const isMoved = this.removed().some(
      ([, other]) => other.binding === binding && other.text === text,
    );
    const isSplit = later.some((other) => {
      const prior = priors.get(other.firstKey);
      return (
        isTwin(other) &&
        prior !== undefined &&
        boundControlText(prior, prompts) !== boundControlText(other, prompts)
      );
    });
    // A copy, or a control whose deletion was rejected, shows what its source
    // shows, and a moved control what it showed before; a piece of a control
    // that stays does not.
    if (isCopy || (isMoved && !isSplit)) {
      addedTexts.set(firstKey, text);
      return;
    }
    const standing = new Set(
      this.withFirstKeys(controlsInStories(after))
        .filter(isTwin)
        .map(({ firstKey: key }) => key),
    );
    if (twins.some((other) => standing.has(other.firstKey))) {
      cut.add(firstKey);
      bindings.set(firstKey, binding);
      return;
    }
    if (control.properties[0].showingPlaceholder === true) {
      const prompt = shownTextOf(control);
      state.addedPrompts.add(prompt);
      prompts.add(prompt);
      addedTexts.set(firstKey, "");
      return;
    }
    bindings.set(firstKey, binding);
    this.recordText({ firstKey, from: undefined, to: text, origin });
  }

  /** What a save writes for the changes recorded, or `undefined` for none. */
  capture(): BoundControlChanges | undefined {
    const { changedAt, bindings, addedTexts, cut, firstKeys } = this.state;
    if (bindings.size === 0) return undefined;
    const { texts, prompts } = this.openedTexts();
    return {
      opened: this.opened,
      prompts: new Set(prompts),
      firstKeys: new Map(firstKeys),
      changedAt: new Map(changedAt),
      addedTexts: new Map(addedTexts),
      changedBindings: [...new Set(bindings.values())],
      removed: this.removed().flatMap(
        ([key, { binding, access, suggestion, text }]) =>
          suggestion !== undefined ||
          cut.has(key) ||
          !changedAt.has(key) ||
          text === (texts.get(key) ?? addedTexts.get(key))
            ? []
            : [{ binding, access, text, at: changedAt.get(key) ?? 0 }],
      ),
      cut: new Set(cut),
    };
  }
}
