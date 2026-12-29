import type { BlockContent, Document } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import type {
  BoundControlChanges,
  BoundControlRecord,
  RemovedBoundControl,
} from "./boundControlChanges";
/**
 * What a session's edits did to its bound controls. Each control an edit
 * touched has one record. A step keeps what it overwrote, so undo and redo put
 * back exactly the records that stood, and nothing is worked out again.
 */
import {
  type BoundControl,
  boundControlsIn,
  boundControlStories,
  boundControlText,
  holdsSuggestedText,
  isShown,
  judgmentOf,
  recordOfUntouched,
  shownTextOf,
  statedTextOf,
} from "./boundControls";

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

/** Every control of a document, those in a pending deletion included. */
const controlsInStories = (document: Document): BoundControl[] =>
  boundControlStories(document).flatMap((blocks) =>
    blocks.flatMap(controlsOfBlock),
  );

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
    for (const block of changed.before) changes.before.push(block);
    for (const block of changed.after) changes.after.push(block);
  }
  return changes;
};

/**
 * What tells a control across an edit, the surest first: its record, its place
 * and text, its text in a paragraph that holds the same texts as before, and
 * its paragraph where that holds as many as before. A move changes how many,
 * and can give a control another one's `w:id`: then its text tells, and only
 * after that its `w:id` or, for one without, its paragraph and its order in
 * the document.
 */
const labelsOf = (controls: readonly BoundControl[]) => {
  // A move can give a control the `w:id` of one bound to another value.
  const idOf = ({ signature, key }: BoundControl) => `${signature} ${key}`;
  const hostOf = ({ signature, paragraphs }: BoundControl) =>
    canonicalJson([signature, paragraphs.at(0)?.paraId?.toUpperCase()]);
  const textsByHost = new Map<string, string[]>();
  for (const control of controls) {
    const host = hostOf(control);
    const texts = textsByHost.get(host);
    if (texts === undefined) textsByHost.set(host, [shownTextOf(control)]);
    else texts.push(shownTextOf(control));
  }
  const held = new Map(
    [...textsByHost].map(([host, texts]) => [
      host,
      { count: String(texts.length), texts: canonicalJson(texts.toSorted()) },
    ]),
  );
  return [
    ({ records }: BoundControl) => records[0],
    (control: BoundControl) => `${idOf(control)} ${shownTextOf(control)}`,
    (control: BoundControl) => {
      const host = hostOf(control);
      return `${host} ${held.get(host)?.texts} ${shownTextOf(control)}`;
    },
    (control: BoundControl) => {
      const host = hostOf(control);
      return `${host} ${held.get(host)?.count} ${control.hasId ? control.key : ""}`;
    },
    (control: BoundControl) => `${hostOf(control)} ${shownTextOf(control)}`,
    (control: BoundControl) => `${control.signature} ${shownTextOf(control)}`,
    (control: BoundControl) =>
      control.hasId ? idOf(control) : hostOf(control),
    ({ hasId, signature }: BoundControl) => (hasId ? undefined : signature),
  ];
};

/** Which control of `earlier` each one of `later` is. */
const pairedControls = (
  earlier: readonly BoundControl[],
  later: readonly BoundControl[],
): Map<BoundControl, BoundControl> => {
  const paired = new Map<BoundControl, BoundControl>();
  const labelsBefore = labelsOf(earlier);
  let left = [...earlier];
  let open = [...later];
  for (const [index, labelOf] of labelsOf(later).entries()) {
    if (left.length === 0 || open.length === 0) break;
    const labelBefore = labelsBefore[index] ?? labelOf;
    const alike = new Map<unknown, BoundControl[]>();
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

/** An edit that shortened the text of a control. */
type Cut = { binding: string; before: string; after: string };

/**
 * Whether `text` is what a cut took out of a control's text. The edit that
 * splits a control may delete some of the text as well, so for that one `text`
 * can be less than what is gone.
 */
const isTakenBy = (
  { before, after }: Cut,
  text: string,
  isSplit: boolean,
): boolean => {
  const left = before.length - after.length - text.length;
  if (text === "" || left < 0 || (left > 0 && !isSplit)) return false;
  if (
    (before.startsWith(after) && before.endsWith(text)) ||
    (before.startsWith(text) && before.endsWith(after))
  )
    return true;
  for (
    let at = before.indexOf(text);
    at !== -1;
    at = before.indexOf(text, at + 1)
  )
    if (before.slice(0, at) + before.slice(at + text.length) === after)
      return true;
  return false;
};

type RecordEntry = {
  type: "record";
  value: BoundControlRecord;
  binding: string;
  shown: string;
};

const recordEntry = (
  control: BoundControl,
  value: BoundControlRecord,
): RecordEntry => ({
  type: "record",
  value,
  binding: control.binding,
  shown: shownTextOf(control),
});

type Entry =
  | { type: "structure" }
  | RecordEntry
  | { type: "removed"; value: RemovedBoundControl }
  | { type: "cut"; value: Cut }
  /** A text a piece holds or held: a copy of a piece is one as well. */
  | { type: "pieceText" };

const pieceTextKey = (binding: string, text: string) =>
  `=${canonicalJson([binding, text])}`;

/** What one undo step of the session did to the entries, by their key. */
type Step = {
  entries: Map<string, { before: Entry | undefined; after: Entry | undefined }>;
  /** How many edits of others there were when it was made or last taken. */
  remoteEdits: number;
};

const holdsControls = ({ before, after }: ChangedBlocks): boolean =>
  [...before, ...after].some((block) => controlsOfBlock(block).length > 0);

/** Add what `next` did to the step it goes on. */
const join = (step: Step, next: Step): void => {
  for (const [key, change] of next.entries)
    step.entries.set(key, {
      before: (step.entries.get(key) ?? change).before,
      after: change.after,
    });
};

export class BoundControlJournal {
  /** Records by the key of their control; what was removed or cut by a number. */
  private readonly entries: Map<string, Entry>;
  /** One step for each the session can undo and redo, the next one last. */
  private readonly past: Step[] = [];
  private readonly undone: Step[] = [];
  private readonly touched: Set<string>;
  private changes: number;
  /** How many controls have a record or had one. */
  private controls: number;
  private remoteEdits = 0;
  private readonly packageKey: object;

  /** A journal for a session, going on from another's. */
  constructor(from?: BoundControlJournal) {
    this.packageKey = from?.packageKey ?? {};
    this.remoteEdits = from?.remoteEdits ?? 0;
    this.entries = new Map(from?.entries);
    this.touched = new Set(from?.touched);
    this.changes = from?.changes ?? 0;
    this.controls = from?.controls ?? 0;
  }

  /** The record of a control, kept from the first time an edit asks for it. */
  private recordOf(control: BoundControl): BoundControlRecord {
    const key = `#${control.key}`;
    const entry = this.entries.get(key);
    if (entry?.type === "record") return entry.value;
    const value = this.newRecord(control);
    this.entries.set(key, recordEntry(control, value));
    return value;
  }

  /** The record of a control, without keeping one for it. */
  private knownOf(control: BoundControl): BoundControlRecord {
    const entry = this.entries.get(`#${control.key}`);
    return entry?.type === "record" ? entry.value : recordOfUntouched(control);
  }

  private newRecord(control: BoundControl): BoundControlRecord {
    this.controls += 1;
    return { ...recordOfUntouched(control), control: this.controls };
  }

  private write(entries: ReadonlyMap<string, Entry | undefined>): Step {
    const step: Step = { entries: new Map(), remoteEdits: this.remoteEdits };
    for (const [key, after] of entries) {
      step.entries.set(key, { before: this.entries.get(key), after });
      if (after === undefined) this.entries.delete(key);
      else this.entries.set(key, after);
    }
    return step;
  }

  /**
   * Record one published commit, and what it did to the session's history. One
   * of several batches gives the documents between them, so that the text its
   * later batch changed is the later one. It is told whether the commit reaches
   * a bound control; one that does not can still have held one in between.
   */
  record(
    before: Document,
    after: Document,
    history: "opened" | "joined" | "undo" | "redo" | "remote",
    documentsBetween?: (isReached: boolean) => readonly Document[],
  ): void {
    if (history === "undo" || history === "redo") {
      const isUndo = history === "undo";
      const [from, to] = isUndo
        ? [this.past, this.undone]
        : [this.undone, this.past];
      const step = from.pop();
      if (step !== undefined) to.push(this.takeBack(step, before, after));
      return;
    }
    const step: Step = { entries: new Map(), remoteEdits: this.remoteEdits };
    const between =
      documentsBetween?.(holdsControls(changesBetween(before, after))) ?? [];
    let from = before;
    for (const to of [...between, after]) {
      join(step, this.write(this.changesOf(from, to)));
      from = to;
    }
    // Another's edit is no step of this session.
    if (history === "remote") {
      this.remoteEdits += 1;
      return;
    }
    this.undone.length = 0;
    const open = history === "joined" ? this.past.at(-1) : undefined;
    if (open === undefined) this.past.push(step);
    else join(open, step);
  }

  /** Forget the oldest steps, as the session does. */
  dropSteps({ undo, redo }: { undo: number; redo: number }): void {
    this.past.splice(0, undo);
    this.undone.splice(0, redo);
  }

  /** Take a step back, giving the one that takes this back again. */
  private takeBack(step: Step, before: Document, after: Document): Step {
    const entries = new Map<string, Entry | undefined>();
    if (step.remoteEdits === this.remoteEdits) {
      for (const [key, change] of step.entries) entries.set(key, change.before);
      return this.write(entries);
    }
    // Another's edit since can have given any control another key: the document
    // tells where each one is, and the step what its record was.
    const were = new Map<number | undefined, RecordEntry>();
    const became = new Map<number | undefined, RecordEntry>();
    for (const [key, change] of step.entries) {
      if (change.before?.type === "record")
        were.set(change.before.value.control, change.before);
      if (change.after?.type === "record")
        became.set(change.after.value.control, change.after);
      if (!key.startsWith("#") && this.entries.get(key) === change.after)
        entries.set(key, change.before);
    }
    const back = [...were.values()].filter(
      ({ value }) => !became.has(value.control),
    );
    const changed = changesBetween(before, after);
    const earlier = controlsOf(changed.before);
    const later = controlsOf(changed.after);
    const paired = pairedControls(earlier, later);
    const records = new Map(
      earlier.map((control) => [control, this.recordOf(control)] as const),
    );
    for (const { key } of earlier) entries.set(`#${key}`, undefined);
    for (const control of later) {
      const from = paired.get(control);
      const record = from && records.get(from);
      const was = were.get(record?.control);
      const now = became.get(record?.control);
      let value = record;
      if (record === undefined || (now !== undefined && was === undefined)) {
        const at = back.findIndex(
          ({ binding, shown }) =>
            binding === control.binding && shown === shownTextOf(control),
        );
        value = at === -1 ? undefined : back.splice(at, 1)[0]?.value;
      }
      // One whose text another changed since keeps what that edit wrote.
      else if (was !== undefined && now?.value.at === record.at)
        ({ value } = was);
      entries.set(
        `#${control.key}`,
        recordEntry(control, value ?? this.newRecord(control)),
      );
    }
    return this.write(entries);
  }

  /** The entries an edit writes. */
  private changesOf(
    before: Document,
    after: Document,
  ): Map<string, Entry | undefined> {
    const entries = new Map<string, Entry | undefined>();
    const changed = changesBetween(before, after);
    const earlier = controlsOf(changed.before);
    const later = controlsOf(changed.after);
    if (earlier.length === 0 && later.length === 0) return entries;
    this.changes += 1;
    const newKey = () => `${String(this.changes)}.${String(entries.size)}`;
    const paired = pairedControls(earlier, later);
    if (
      changed.before.length !== changed.after.length ||
      paired.size !== earlier.length ||
      paired.size !== later.length ||
      later.some((control) => {
        const prior = paired.get(control);
        return (
          !prior ||
          control.suggestion !== prior.suggestion ||
          control.paragraphs.at(0)?.paraId !== prior.paragraphs.at(0)?.paraId
        );
      })
    )
      entries.set("structure", { type: "structure" });
    const staying = new Set(paired.values());
    for (const control of earlier) {
      if (staying.has(control)) continue;
      const { binding, access, suggestion } = control;
      const record = this.recordOf(control);
      this.touched.add(binding);
      entries.set(`#${control.key}`, undefined);
      entries.set(newKey(), {
        type: "removed",
        value: {
          binding,
          access,
          shown: shownTextOf(control),
          text: statedTextOf(control, record),
          isCounted: suggestion === undefined || record.standing !== undefined,
          record,
        },
      });
    }
    const added: BoundControl[] = [];
    const kept = new Map<string, Entry>();
    for (const control of later) {
      const from = paired.get(control);
      if (from === undefined) {
        added.push(control);
        continue;
      }
      const isSame =
        from.suggestion === control.suggestion &&
        from.records.length === control.records.length &&
        from.records.every((record, at) => record === control.records[at]);
      if (isSame && from.key === control.key) continue;
      const { binding } = control;
      this.touched.add(binding);
      const record = this.recordOf(from);
      const was = statedTextOf(from, record);
      const { standing: stood, ...own } = record;
      const standing =
        control.suggestion === "insertion"
          ? (stood ?? (from.suggestion === "insertion" ? undefined : was))
          : undefined;
      // One made before stays in the record, whatever is suggested since.
      const judgment = judgmentOf(control, record);
      const next = {
        ...own,
        ...(standing !== undefined && { standing }),
        ...(judgment && { judgment }),
      };
      const now = statedTextOf(control, next);
      // What a paste can hold is what the control showed.
      const shownBefore = shownTextOf(from);
      const shown = shownTextOf(control);
      const pendingBefore = holdsSuggestedText(from);
      const pendingNow = holdsSuggestedText(control);
      if (record.added === "piece")
        entries.set(pieceTextKey(binding, shown), { type: "pieceText" });
      if (shown.length < shownBefore.length) {
        entries.set(newKey(), {
          type: "cut",
          value: { binding, before: shownBefore, after: shown },
        });
      }
      if (from.key !== control.key) entries.set(`#${from.key}`, undefined);
      kept.set(
        `#${control.key}`,
        recordEntry(
          control,
          isSame
            ? record
            : {
                ...next,
                isTouched: true,
                ...((pendingBefore || pendingNow) &&
                  (shownBefore !== shown ||
                    now !== was ||
                    pendingBefore !== pendingNow) && {
                    proposalChanged: true as const,
                  }),
                ...(now !== was && {
                  at: this.changes,
                  // Accepting changes what stands, not what is shown.
                  isAccepted: shown === shownBefore,
                }),
              },
        ),
      );
    }
    // Read only here: an edit that adds no control need not go through them.
    const standing =
      added.length === 0 ? [] : [...new Map([...this.entries, ...entries])];
    const removed = standing.flatMap(([key, entry]) =>
      entry?.type === "removed" ? [{ key, value: entry.value }] : [],
    );
    const cuts = standing.flatMap(([cutKey, entry]) =>
      entry?.type === "cut"
        ? [{ ...entry.value, isSplit: entries.has(cutKey) }]
        : [],
    );
    for (const control of added) {
      const { binding, key } = control;
      const shown = shownTextOf(control);
      this.touched.add(binding);
      // One back with the text it left with is the same control, moved.
      const at = removed.findLastIndex(
        ({ value }) => value.binding === binding && value.shown === shown,
      );
      const [back] = at === -1 ? [] : removed.splice(at, 1);
      if (back !== undefined) {
        entries.set(back.key, undefined);
        kept.set(`#${key}`, recordEntry(control, back.value.record));
        continue;
      }
      const own = this.newRecord(control);
      const alike = (document: Document, text: string) =>
        controlsInStories(document).filter(
          (other) => other.binding === binding && shownTextOf(other) === text,
        );
      const sources = alike(before, shown).map((other) => this.knownOf(other));
      // A copy of a control filled in over its prompt is still marked.
      const prompt = own.prompt && (sources[0] ?? own).prompt;
      const isUntyped =
        sources.length > 0 &&
        sources.every(
          (source) =>
            source.isUntyped === true ||
            (source.added === undefined &&
              source.base === (shown === source.prompt ? "" : shown)),
        );
      const pieceText = pieceTextKey(binding, shown);
      const isPiece =
        this.entries.has(pieceText) ||
        cuts.some(
          (cut) =>
            cut.binding === binding &&
            isTakenBy(cut, shown, cut.isSplit) &&
            // A text taken whole is a piece only while its control stays empty.
            (cut.after !== "" || alike(after, "").some(isShown)),
        );
      if (isPiece) entries.set(pieceText, { type: "pieceText" });
      kept.set(
        `#${key}`,
        recordEntry(control, {
          ...own,
          prompt,
          base: boundControlText(control, prompt),
          added: isPiece ? "piece" : "copy",
          isUntyped: isUntyped && !isPiece,
        }),
      );
    }
    // A move can give a control the key another one had.
    for (const [key, entry] of kept) entries.set(key, entry);
    return entries;
  }

  /** What a save writes for the changes recorded, or `undefined` for none. */
  capture(scope?: "local" | "room"): BoundControlChanges | undefined {
    if (this.touched.size === 0) return undefined;
    return {
      ...(scope === "local" &&
        this.remoteEdits === 0 && {
          localPackage: {
            key: this.packageKey,
            structure: this.entries.has("structure")
              ? ("changed" as const)
              : ("stable" as const),
          },
        }),
      records: new Map(
        [...this.entries].flatMap(([key, entry]) =>
          entry.type === "record" ? [[key.slice(1), entry.value]] : [],
        ),
      ),
      removed: [...this.entries.values()].flatMap((entry) =>
        entry.type === "removed" ? [entry.value] : [],
      ),
      changedBindings: [...this.touched],
    };
  }
}
