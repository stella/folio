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

/** The paragraph a control starts in, for those alike in tag and binding. */
const hostOf = ({ signature, paragraphs }: BoundControl): string =>
  canonicalJson([signature, paragraphs.at(0)?.paraId?.toUpperCase()]);

/** The paragraph a control starts in and its `w:id`, or its text without one. */
const placeOf = (control: BoundControl): string =>
  `${hostOf(control)} ${control.hasId ? control.key : `=${boundControlText(control, undefined)}`}`;

/**
 * What tells a control across an edit, the surest first: its record, for one
 * without a `w:id` its paragraph and content, its place and text, its text in a
 * paragraph that holds the same texts as before, its paragraph where that holds
 * as many as before. A move changes how many, and can give a control another
 * one's `w:id`: then its text tells, and only after that its `w:id` or, for one
 * without, its paragraph and its order in the document.
 */
const labelsOf = (controls: readonly BoundControl[]) => {
  // A move can give a control the `w:id` of one bound to another value.
  const idOf = ({ signature, key }: BoundControl) => `${signature} ${key}`;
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
    // One can show with a suggestion in it what its neighbour does without.
    (control: BoundControl) =>
      control.hasId
        ? undefined
        : `${hostOf(control)} ${canonicalJson(control.content)}`,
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

/** What became of controls alike in a paragraph, going by their order in it. */
type Recut = {
  /**
   * `stands`: as many controls with the same texts, struck or not. `recut`: cut
   * in more or joined to fewer. `unproven`: fewer, and one that is gone is not
   * known to be a piece. `left`: fewer, as a part of the text went.
   */
  kind: "stands" | "recut" | "unproven" | "left";
  /** How many controls hold the text now. */
  count: number;
  /** The control each one is, those struck included; none for a new piece. */
  from: Map<BoundControl, BoundControl>;
  /** The controls that joined each one, itself aside. */
  joined: Map<BoundControl, BoundControl[]>;
  /** The control each new piece was cut from. */
  cutFrom: Map<BoundControl, BoundControl>;
};

/**
 * The paragraphs where the controls alike in tag and binding hold the same text
 * in the same order as before, those struck included. Each is then the control
 * that began at the same place in that text. With more or fewer of them they
 * were cut or joined, and no one edited their value, if each that is gone is a
 * piece cut before. With any other, its text can have been deleted and typed
 * again, or the session opened with the pieces: that counts as an edit, and a
 * save says so where it replaces another.
 *
 * Where text went with some of them and all but one were pieces cut from that
 * one, the first one left is it, whichever part it held.
 */
const recutOnly = (
  { before, after }: ChangedBlocks,
  recordOf: (control: BoundControl) => BoundControlRecord | undefined,
): Map<string, Recut> => {
  const isPiece = (control: BoundControl) =>
    recordOf(control)?.added === "piece";
  const heldIn = (blocks: readonly BlockContent[]) => {
    const held = new Map<string, BoundControl[]>();
    for (const control of blocks.flatMap(controlsOfBlock)) {
      if (control.suggestion === "insertion") continue;
      const host = hostOf(control);
      const known = held.get(host);
      if (known === undefined) held.set(host, [control]);
      else known.push(control);
    }
    return held;
  };
  const textOf = (control: BoundControl) =>
    boundControlText(control, undefined);
  const startsOf = (controls: readonly BoundControl[]) => {
    const starts = new Map<number, BoundControl>();
    let at = 0;
    for (const control of controls) {
      const { length } = textOf(control);
      if (length > 0 || !starts.has(at)) starts.set(at, control);
      at += length;
    }
    return starts;
  };
  const suggestedIn = (blocks: readonly BlockContent[], host: string) =>
    blocks
      .flatMap(controlsOfBlock)
      .filter(
        (control) =>
          control.suggestion === "insertion" && hostOf(control) === host,
      ).length;
  const earlier = heldIn(before);
  const now = heldIn(after);
  // A split or a move takes a control to another paragraph: it is not gone.
  const entered = new Set(
    [...now].flatMap(([host, [first, ...rest]]) =>
      first !== undefined && rest.length >= (earlier.get(host)?.length ?? 0)
        ? first.signature
        : [],
    ),
  );
  const recuts = new Map<string, Recut>();
  for (const [host, controls] of now) {
    const were = earlier.get(host);
    // One suggested in place of another is not that one, once it is accepted.
    if (
      were === undefined ||
      suggestedIn(before, host) !== suggestedIn(after, host)
    )
      continue;
    const count = controls.length;
    if (were.map(textOf).join("") !== controls.map(textOf).join("")) {
      const [first] = controls;
      const [whole, ...others] = were.filter((control) => !isPiece(control));
      if (
        count < were.length &&
        first !== undefined &&
        whole !== undefined &&
        others.length === 0 &&
        were.every(
          (control) =>
            control === whole ||
            recordOf(control)?.cutFrom === (recordOf(whole)?.control ?? 0),
        ) &&
        !entered.has(first.signature) &&
        (isShown(first) || !isShown(whole))
      )
        recuts.set(host, {
          kind: "left",
          count,
          from: new Map([[first, whole]]),
          joined: new Map(),
          cutFrom: new Map(),
        });
      continue;
    }
    const startsBefore = startsOf(were);
    const from = new Map<BoundControl, BoundControl>();
    const cutFrom = new Map<BoundControl, BoundControl>();
    for (const [at, control] of startsOf(controls)) {
      const was = startsBefore.get(at);
      if (was !== undefined) {
        from.set(control, was);
        continue;
      }
      const [, held] =
        [...startsBefore].findLast(([start]) => start < at) ?? [];
      if (held !== undefined) cutFrom.set(control, held);
    }
    const kept = new Set(from.values());
    const joined = new Map<BoundControl, BoundControl[]>();
    const starts = [...startsOf(controls)];
    for (const [start, control] of startsBefore) {
      const [, into] = starts.findLast(([at]) => at <= start) ?? [];
      if (into !== undefined && !kept.has(control))
        joined.set(into, [...(joined.get(into) ?? []), control]);
    }
    const isKept = [...from].every(
      ([control, was]) => !control.hasId || control.key === was.key,
    );
    if (were.length !== count) {
      const isProven =
        isKept &&
        were.every((control) => kept.has(control) || isPiece(control));
      recuts.set(host, {
        kind: isProven ? "recut" : "unproven",
        count,
        from,
        joined,
        cutFrom,
      });
    } else if (isKept && from.size === count && kept.size === count)
      recuts.set(host, { kind: "stands", count, from, joined, cutFrom });
  }
  return recuts;
};

/** A control where it stands, with its text. */
const textAtPlace = (control: BoundControl): string =>
  canonicalJson([placeOf(control), boundControlText(control, undefined)]);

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

/** The record a struck control comes back with: a part of it lost is an edit. */
const restoredRecordOf = ({
  record,
  lostAt,
}: Pick<RemovedBoundControl, "record" | "lostAt">): BoundControlRecord =>
  lostAt === undefined
    ? record
    : { ...record, isTouched: true, at: lostAt, isAccepted: true };

type Entry =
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

  /** A journal for a session, going on from another's. */
  constructor(from?: BoundControlJournal) {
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
    // One a piece stood in for is back beside it: the piece is a piece again.
    const told = new Map<BoundControl, BoundControlRecord>();
    for (const [control, from] of paired) {
      const now = this.recordOf(from);
      const whole = were.get(now.control);
      const piece = back.find(
        ({ value }) =>
          value.cutFrom !== undefined && value.cutFrom === whole?.value.control,
      );
      const isFree = (other: BoundControl) =>
        other === control ||
        (!paired.has(other) && hostOf(other) === hostOf(control));
      const own = later.find(
        (other) => isFree(other) && shownTextOf(other) === whole?.shown,
      );
      const rest = later.find((other) => isFree(other) && other !== own);
      if (!whole || !piece || !own || !rest) continue;
      told.set(own, whole.value);
      // What another typed since was typed in the piece.
      told.set(
        rest,
        shownTextOf(rest) === piece.shown
          ? piece.value
          : { ...piece.value, at: now.at, isTouched: true },
      );
    }
    for (const control of later) {
      const known = told.get(control);
      if (known !== undefined) {
        entries.set(`#${control.key}`, recordEntry(control, known));
        continue;
      }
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

  /** What a struck control left with, by where it stands. */
  private struckEntryOf(
    control: BoundControl,
  ): { key: string; value: RemovedBoundControl } | undefined {
    const place = placeOf(control);
    const left = [...this.entries].findLast(
      ([, entry]) => entry.type === "removed" && entry.value.place === place,
    );
    if (left === undefined) return undefined;
    const [key, entry] = left;
    return entry.type === "removed" ? { key, value: entry.value } : undefined;
  }

  /** The record of a control, or the one a struck control left with. */
  private standingOf(control: BoundControl): BoundControlRecord | undefined {
    if (isShown(control)) return this.knownOf(control);
    const struck = this.struckEntryOf(control);
    return struck && restoredRecordOf(struck.value);
  }

  /**
   * The record a control goes on with once others joined it: what someone typed
   * in one of those is typed in it, in its place among all edits.
   */
  private joinedBy(
    record: BoundControlRecord,
    joined: readonly BoundControl[],
    isAlone: boolean,
  ): BoundControlRecord {
    let last = record;
    // A part deleted while others stood beside it counts once it is whole.
    if (isAlone && (record.lostAt ?? 0) > record.at)
      last = { ...record, at: record.lostAt ?? 0, isAccepted: false };
    for (const control of joined) {
      const other = this.standingOf(control);
      if (other !== undefined && other.at > last.at) last = other;
    }
    if (last === record) return record;
    const { at, isAccepted = false } = last;
    return { ...record, at, isAccepted };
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
    if (!holdsControls(changed)) return entries;
    this.changes += 1;
    const newKey = () => `${String(this.changes)}.${String(entries.size)}`;
    const recut = recutOnly(changed, (control) => this.standingOf(control));
    const wasAt = (control: BoundControl) => {
      const found = recut.get(hostOf(control));
      return found?.kind === "unproven" ? undefined : found?.from.get(control);
    };
    const joinedTo = (control: BoundControl) =>
      (isRecut(control) && recut.get(hostOf(control))?.joined.get(control)) ||
      [];
    const isAlone = (control: BoundControl) =>
      recut.get(hostOf(control))?.count === 1;
    const isLeft = (control: BoundControl) =>
      recut.get(hostOf(control))?.kind === "left" &&
      wasAt(control) !== undefined;
    const isRecut = (control: BoundControl) =>
      recut.get(hostOf(control))?.kind === "recut";
    const struck = changed.before
      .flatMap(controlsOfBlock)
      .filter((control) => !isShown(control));
    const struckHosts = new Set(struck.map(hostOf));
    // The order tells these; the others go by what they hold.
    const told = new Map<BoundControl, BoundControl>();
    for (const control of later) {
      const from = wasAt(control);
      if (from !== undefined) told.set(control, from);
    }
    const were = new Set(told.values());
    const paired = pairedControls(
      earlier.filter((control) => !isRecut(control) && !were.has(control)),
      later.filter((control) => !isRecut(control) && !told.has(control)),
    );
    for (const [control, from] of told) {
      if (isShown(from)) paired.set(control, from);
      // What went from it is a part of it, should a paste bring it back.
      if (isLeft(control))
        entries.set(pieceTextKey(control.binding, shownTextOf(from)), {
          type: "pieceText",
        });
    }
    const staying = new Set(paired.values());
    const shownHosts = new Set(later.map(hostOf));
    const struckNow = changed.after
      .flatMap(controlsOfBlock)
      .filter(({ suggestion }) => suggestion === "deletion");
    // Pieces one strike joined leave as the one control it holds.
    const struckAs = new Map<BoundControl, BoundControl>();
    for (const control of struckNow) {
      const from = wasAt(control);
      if (from !== undefined && joinedTo(control).length > 0)
        struckAs.set(from, control);
    }
    for (const control of earlier) {
      if (staying.has(control)) continue;
      const { binding, access, suggestion } = control;
      const left = struckAs.get(control) ?? control;
      const record = this.joinedBy(
        this.recordOf(control),
        joinedTo(left),
        isAlone(left),
      );
      this.touched.add(binding);
      entries.set(`#${control.key}`, undefined);
      entries.set(newKey(), {
        type: "removed",
        value: {
          binding,
          access,
          place: placeOf(left),
          shown: shownTextOf(left),
          text: statedTextOf(left, record),
          // One that joined another is not gone: that one states its text.
          isCounted:
            (suggestion === undefined || record.standing !== undefined) &&
            !(isRecut(control) && shownHosts.has(hostOf(control))),
          record,
        },
      });
    }
    // One cut while it is struck comes back as its pieces, or a part of them.
    for (const control of struckNow) {
      const found = recut.get(hostOf(control));
      const from = wasAt(control);
      const whole = from ?? found?.cutFrom.get(control);
      if (whole === undefined || isShown(whole)) continue;
      const left = this.struckEntryOf(whole);
      if (left === undefined) continue;
      const { key, value } = left;
      const shown = shownTextOf(control);
      if (from === undefined) {
        const own = this.newRecord(control);
        entries.set(newKey(), {
          type: "removed",
          value: {
            ...value,
            place: placeOf(control),
            shown,
            text: shown,
            isCounted: false,
            lostAt: undefined,
            record: {
              ...own,
              added: "piece",
              cutFrom: value.record.cutFrom ?? value.record.control,
              isUntyped: false,
            },
          },
        });
        entries.set(pieceTextKey(control.binding, shown), {
          type: "pieceText",
        });
        continue;
      }
      if (found?.kind !== "left") {
        if (placeOf(control) !== value.place)
          entries.set(key, {
            type: "removed",
            value: { ...value, place: placeOf(control) },
          });
        continue;
      }
      // The part it lost is decided, but the rest still states what it stood
      // for: the loss counts from now on, once the rest comes back. One deleted
      // while it was shown is an edit at once.
      const isShownPart = earlier.some(
        (other) => hostOf(other) === hostOf(control),
      );
      // With others still beside it, a piece goes by its own text.
      if (shown === value.shown && !isAlone(control)) {
        const { record } = value;
        entries.set(key, {
          type: "removed",
          value: { ...value, record: { ...record, lostAt: this.changes } },
        });
        continue;
      }
      const piece = this.struckEntryOf(control);
      if (piece !== undefined) entries.set(piece.key, undefined);
      entries.set(key, {
        type: "removed",
        value: {
          ...value,
          place: placeOf(control),
          shown,
          ...(isShownPart
            ? {
                text: boundControlText(control, undefined),
                record: restoredRecordOf({
                  record: value.record,
                  lostAt: this.changes,
                }),
              }
            : { lostAt: this.changes }),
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
      // One left as another part of it went lost text, though it is as it was.
      const isSame =
        !isLeft(control) &&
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
      // With others still beside it, a piece goes by its own text.
      const isEdited =
        (isLeft(control) && isAlone(control)) ||
        (now !== was && !isRecut(control));
      // What a paste can hold is what the control showed.
      const shownBefore = shownTextOf(from);
      const shown = shownTextOf(control);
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
                ...this.joinedBy(next, joinedTo(control), isAlone(control)),
                isTouched: true,
                ...(isLeft(control) && { lostAt: this.changes }),
                ...(isEdited && {
                  at: this.changes,
                  // Accepting changes what stands, not what is shown.
                  isAccepted: isLeft(control)
                    ? struckHosts.has(hostOf(control))
                    : shown === shownBefore ||
                      recut.get(hostOf(control))?.kind === "unproven",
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
    const struckPlaces = new Set(
      added.length === 0
        ? []
        : controlsInStories(after).flatMap((control) =>
            isShown(control) ? [] : placeOf(control),
          ),
    );
    // What was struck and is not any more stands as it stood.
    const struckBefore = new Set(struck.map(textAtPlace));
    for (const control of added) {
      const { binding, key } = control;
      const shown = shownTextOf(control);
      this.touched.add(binding);
      // One back with the text it left with is the same control, moved.
      // Beside one still struck where it stood, a piece is not that one.
      const isRestored =
        control.suggestion !== "insertion" &&
        (isRecut(control) || struckBefore.has(textAtPlace(control)));
      // It is the one struck where it stands now, whatever joined it since.
      const place = placeOf(wasAt(control) ?? control);
      // One cut just now is no other that went, though it reads the same.
      const isNewPiece = isRecut(control) && wasAt(control) === undefined;
      const moved = removed.findLastIndex(
        ({ value }) =>
          !isNewPiece &&
          value.binding === binding &&
          value.shown === shown &&
          !(
            isRestored &&
            value.place !== place &&
            struckPlaces.has(value.place)
          ),
      );
      const same =
        isRestored || isLeft(control)
          ? removed.findLastIndex(({ value }) => value.place === place)
          : -1;
      const at = moved === -1 || same !== -1 ? same : moved;
      const [back] = at === -1 ? [] : removed.splice(at, 1);
      if (back !== undefined) {
        const { text } = back.value;
        // A paste can bring it back anywhere, so its place proves nothing more.
        const record = isRestored
          ? this.joinedBy(
              restoredRecordOf({
                record: back.value.record,
                lostAt: isLeft(control) ? this.changes : back.value.lostAt,
              }),
              joinedTo(control),
              isAlone(control),
            )
          : { ...back.value.record, cutFrom: undefined, lostAt: undefined };
        const now = statedTextOf(control, record);
        entries.set(back.key, undefined);
        kept.set(
          `#${key}`,
          recordEntry(
            control,
            isRestored || back.value.shown === shown || now === text
              ? record
              : {
                  ...record,
                  isTouched: true,
                  at: this.changes,
                  // The struck part before it was accepted, and it is the rest.
                  isAccepted: isLeft(control),
                },
          ),
        );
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
        (isRestored &&
          isRecut(control) &&
          (recut.get(hostOf(control))?.count ?? 0) > 1) ||
        this.entries.has(pieceText) ||
        cuts.some(
          (cut) =>
            cut.binding === binding &&
            isTakenBy(cut, shown, cut.isSplit) &&
            // A text taken whole is a piece only while its control stays empty.
            (cut.after !== "" || alike(after, "").some(isShown)),
        );
      if (isPiece) entries.set(pieceText, { type: "pieceText" });
      const whole = isRecut(control)
        ? recut.get(hostOf(control))?.cutFrom.get(control)
        : undefined;
      const wholeRecord = whole && this.standingOf(whole);
      kept.set(
        `#${key}`,
        recordEntry(control, {
          ...own,
          prompt,
          base: boundControlText(control, prompt),
          added: isPiece ? "piece" : "copy",
          cutFrom: wholeRecord?.cutFrom ?? wholeRecord?.control,
          isUntyped: isUntyped && !isPiece,
        }),
      );
    }
    // A move can give a control the key another one had.
    for (const [key, entry] of kept) entries.set(key, entry);
    return entries;
  }

  /** What a save writes for the changes recorded, or `undefined` for none. */
  capture(): BoundControlChanges | undefined {
    if (this.touched.size === 0) return undefined;
    return {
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
