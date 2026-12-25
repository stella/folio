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
import { canonicalJson } from "../utils/canonicalJson";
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

const countBy = (labels: readonly string[]): Map<string, number> => {
  const counts = new Map<string, number>();
  for (const label of labels) counts.set(label, (counts.get(label) ?? 0) + 1);
  return counts;
};

/**
 * What tells a control across an edit, the surest first: its record, its place
 * and text, its paragraph and text. A move can give a control another one's
 * `w:id`, so its text comes before that; one without a `w:id` is told by its
 * paragraph where that holds as many as before, its text, its paragraph and,
 * last, the order in the document.
 */
const labelsOf = (controls: readonly BoundControl[]) => {
  const hostOf = ({ signature, paragraphs }: BoundControl) =>
    canonicalJson([signature, paragraphs.at(0)?.paraId?.toUpperCase()]);
  const inHost = countBy(controls.map(hostOf));
  return [
    ({ records }: BoundControl) => records[0],
    (control: BoundControl) => `${control.key} ${shownTextOf(control)}`,
    (control: BoundControl) => `${hostOf(control)} ${shownTextOf(control)}`,
    (control: BoundControl) => {
      const host = hostOf(control);
      return control.hasId ? undefined : `${host} ${String(inHost.get(host))}`;
    },
    (control: BoundControl) => `${control.signature} ${shownTextOf(control)}`,
    (control: BoundControl) => (control.hasId ? control.key : hostOf(control)),
    ({ hasId, signature }: BoundControl) => (hasId ? undefined : signature),
  ];
};

/** Which control of `earlier` each one of `later` is. */
const pairedControls = (
  earlier: readonly KnownControl[],
  later: readonly BoundControl[],
): Map<BoundControl, KnownControl> => {
  const paired = new Map<BoundControl, KnownControl>();
  const labelsBefore = labelsOf(earlier);
  let left = [...earlier];
  let open = [...later];
  for (const [index, labelOf] of labelsOf(later).entries()) {
    if (left.length === 0 || open.length === 0) break;
    const labelBefore = labelsBefore[index] ?? labelOf;
    const alike = new Map<unknown, KnownControl[]>();
    for (const control of left) {
      const label = labelBefore(control);
      if (label === undefined) continue;
      const known = alike.get(label);
      if (known === undefined) alike.set(label, [control]);
      else known.push(control);
    }
    for (const control of open) {
      const from = alike.get(labelOf(control))?.shift();
      if (from !== undefined) paired.set(control, from);
    }
    const taken = new Set(paired.values());
    left = left.filter((control) => !taken.has(control));
    open = open.filter((control) => !paired.has(control));
  }
  return paired;
};

/**
 * Whether `text` is a piece an edit took out of a control that held `before`
 * and kept `after`.
 */
const isPieceOf = (text: string, before: string, after: string): boolean =>
  text !== "" &&
  after !== "" &&
  text.length + after.length <= before.length &&
  ((before.startsWith(after) && before.endsWith(text)) ||
    (before.startsWith(text) && before.endsWith(after)) ||
    before
      .split(text)
      .some(
        (_, at, parts) =>
          at > 0 &&
          parts.slice(0, at).join(text) + parts.slice(at).join(text) === after,
      ));

type RemovedControl = Pick<
  BoundControl,
  "binding" | "access" | "suggestion"
> & { key: string; text: string };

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
   * one that put it back. An undo takes the last off again.
   */
  removals: Map<string, (RemovedControl | null)[]>;
  cut: Set<string>;
  /** The first key of each control whose key is another one now. */
  firstKeys: Map<string, string>;
  /** The prompt of each control added since that is marked as showing one. */
  addedPrompts: Map<string, string>;
  /** What each control pasted beside others on its node came with. */
  pasted: Map<string, string>;
};

export class BoundControlJournal {
  private readonly opened: Document;
  private readonly state: JournalState;
  private known:
    | { texts: ReadonlyMap<string, string>; prompts: Map<string, string> }
    | undefined;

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
          addedPrompts: new Map(),
          pasted: new Map(),
        };
  }

  /** The value of each control as opened, and its prompt, read once needed. */
  private openedTexts() {
    if (this.known === undefined) {
      const controls = controlsInStories(this.opened);
      const prompts = new Map([
        ...controls
          .filter(({ properties }) => properties[0].showingPlaceholder)
          .map((control) => [control.key, shownTextOf(control)] as const),
        ...this.state.addedPrompts,
      ]);
      this.known = {
        texts: new Map(
          controls.map((control) => [
            control.key,
            boundControlText(control, prompts.get(control.key)),
          ]),
        ),
        prompts,
      };
    }
    return this.known;
  }

  /** The value a control states now. */
  private textOf(control: KnownControl): string {
    const { prompts } = this.openedTexts();
    const shown = shownTextOf(control);
    // A control in a tracked deletion has a key of its own.
    const prompt =
      prompts.get(control.firstKey) ??
      (!isShown(control) && [...prompts.values()].includes(shown)
        ? shown
        : undefined);
    return boundControlText(control, prompt);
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

  private isKnown(firstKey: string): boolean {
    const { texts, addedTexts, cut } = this.state;
    return (
      this.openedTexts().texts.has(firstKey) ||
      texts.has(firstKey) ||
      addedTexts.has(firstKey) ||
      cut.has(firstKey)
    );
  }

  /** Each control an edit left with its first key, or a new one for a new control. */
  private followed({
    before,
    stood,
    earlier,
    later,
    origin,
  }: {
    before: Document;
    stood: () => readonly KnownControl[];
    earlier: readonly KnownControl[];
    later: readonly BoundControl[];
    origin: CanonicalOrigin;
  }): KnownControl[] {
    const { firstKeys } = this.state;
    const paired = pairedControls(earlier, later);
    let taken: Set<string> | undefined;
    const followed = later.map((control) => {
      const { key, binding } = control;
      const from = paired.get(control);
      if (from !== undefined) return { ...control, firstKey: from.firstKey };
      taken ??= new Set(stood().map(({ firstKey }) => firstKey));
      const removed =
        origin === "undo"
          ? this.removed().find(([, other]) => other.key === key)
          : undefined;
      let firstKey = removed?.[0] ?? firstKeys.get(key) ?? key;
      // A control pasted later can have the `w:id` of one no longer there.
      const isBack =
        origin === "undo" ||
        deletedControlsIn(before).some(
          (other) =>
            other.binding === binding &&
            shownTextOf(other) === shownTextOf(control),
        );
      while (taken.has(firstKey) || (!isBack && this.isKnown(firstKey)))
        firstKey += "+";
      taken.add(firstKey);
      return { ...control, firstKey };
    });
    for (const { key, firstKey } of followed)
      if (key === firstKey) firstKeys.delete(key);
      else firstKeys.set(key, firstKey);
    return followed;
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
    const later = this.followed({
      before,
      stood,
      earlier,
      later: found,
      origin,
    });
    const { bindings } = state;
    const priors = new Map(
      earlier.map((control) => [control.firstKey, control]),
    );
    const left = new Set(later.map(({ firstKey }) => firstKey));
    const added: KnownControl[] = [];
    for (const control of later) {
      const { firstKey } = control;
      const prior = priors.get(firstKey);
      if (prior === undefined) {
        added.push(control);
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
        from: this.textOf(prior),
        to: this.textOf(control),
        origin,
      });
    }
    // What the edit left of a control tells a piece of it.
    for (const control of added)
      this.recordAdded({ control, before, stood, after, origin });
    for (const control of earlier) {
      const { firstKey, key, binding, access, suggestion } = control;
      if (left.has(firstKey)) continue;
      // An undo takes back what added a control, and its value with it.
      if (origin === "undo") {
        state.removals.get(firstKey)?.pop();
        continue;
      }
      this.recordRemoval(firstKey, {
        key,
        binding,
        access,
        text: this.textOf(control),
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
  }: {
    control: KnownControl;
    before: Document;
    /** Every control before the edit. */
    stood: () => readonly KnownControl[];
    after: Document;
    origin: CanonicalOrigin;
  }): void {
    const { state } = this;
    const { removals, cut, bindings, addedTexts, texts } = state;
    const { prompts } = this.openedTexts();
    const { firstKey, binding } = control;
    if (this.isKnown(firstKey)) {
      const from = removals.get(firstKey)?.at(-1)?.text;
      if (origin === "undo") removals.get(firstKey)?.pop();
      else this.recordRemoval(firstKey, null);
      if (from !== undefined)
        this.recordText({ firstKey, from, to: this.textOf(control), origin });
      return;
    }
    const isTwin = (other: KnownControl) =>
      other.binding === binding && other.firstKey !== firstKey;
    const twins = stood().filter(isTwin);
    const moved = this.removed().filter(
      ([, other]) => other.binding === binding,
    );
    if (control.properties[0].showingPlaceholder === true) {
      // A copy of a control filled in over its prompt is still marked.
      const shown = shownTextOf(control);
      const source =
        twins.find((twin) => this.textOf(twin) === shown)?.firstKey ??
        moved.find(([, { text }]) => text === shown)?.[0];
      const prompt = source === undefined ? shown : prompts.get(source);
      if (prompt !== undefined) {
        state.addedPrompts.set(firstKey, prompt);
        prompts.set(firstKey, prompt);
      }
    }
    const text = this.textOf(control);
    const isCopy = [
      ...twins,
      ...this.withFirstKeys(deletedControlsIn(before)).filter(isTwin),
    ].some((other) => this.textOf(other) === text);
    const sources = moved.filter(([, other]) => other.text === text);
    const isMoved = sources.length > 0;
    const left = new Set(
      this.withFirstKeys(controlsInStories(after)).map(
        ({ firstKey: key }) => key,
      ),
    );
    const staying = twins.filter((twin) => left.has(twin.firstKey));
    const isPiece = staying.some((twin) => {
      const held = [...(texts.get(twin.firstKey) ?? [])];
      return (
        held.every(([whole]) => whole !== text) &&
        held.some(([whole, at]) =>
          held.some(
            ([rest, later]) => later > at && isPieceOf(text, whole, rest),
          ),
        )
      );
    });
    if (isPiece && !isCopy) {
      cut.add(firstKey);
      bindings.set(firstKey, binding);
      return;
    }
    // Beside others on its node, a control pasted whole states nothing new,
    // and a save fills it as it does them.
    if (
      staying.length > 0 &&
      (!isMoved || sources.some(([key]) => state.pasted.has(key)))
    ) {
      state.pasted.set(firstKey, canonicalJson(control.content));
      if (!isCopy) bindings.set(firstKey, binding);
    }
    // A control whose deletion was rejected shows what it showed, and a moved
    // one what it showed before.
    if (isCopy || isMoved || staying.length > 0 || prompts.has(firstKey)) {
      addedTexts.set(firstKey, text);
      return;
    }
    bindings.set(firstKey, binding);
    this.recordText({ firstKey, from: undefined, to: text, origin });
  }

  /** What a save writes for the changes recorded, or `undefined` for none. */
  capture(): BoundControlChanges | undefined {
    const { changedAt, bindings, addedTexts, cut, firstKeys, pasted } =
      this.state;
    if (bindings.size === 0) return undefined;
    const { texts, prompts } = this.openedTexts();
    return {
      opened: this.opened,
      prompts: new Map(prompts),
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
      pasted: new Map(pasted),
    };
  }
}
