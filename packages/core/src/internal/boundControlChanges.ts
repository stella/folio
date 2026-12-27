/** What a save is told of a session's edits to bound controls. */

/** What a session knows of a control one of its edits touched. */
export type BoundControlRecord = {
  /** Tells the control for as long as the session goes on, whatever its key. */
  control?: number;
  /** The text it holds while no edit gave it another. */
  base: string;
  /** When its text last changed: of two controls on one node, the later wins. */
  at: number;
  /** The prompt it came with, where it is marked as showing one. */
  prompt?: string | undefined;
  /** Whether an edit changed it since it came, its text or not. */
  isTouched: boolean;
  /**
   * Whether accepting a suggestion last changed its text, which can replace
   * what was typed in another control on its node.
   */
  isAccepted?: boolean;
  /** What it showed when it came holding tracked text no one had judged. */
  suggested?: string;
  /**
   * What it stated when a suggestion over all of it put another in its place,
   * which it states until that one is accepted.
   */
  standing?: string;
  /** Set once every suggestion it came with was judged, whatever came after. */
  judgment?: BoundControlJudgment;
  /**
   * Set for a control an edit added: a `copy`, which shows the value of the
   * others on its node until it is edited, or a `piece` cut from another,
   * whose text is its own. The only one on its node states its text.
   */
  added?: "copy" | "piece";
  /** The {@link control} a piece was cut from, where the edit shows which. */
  cutFrom?: number | undefined;
  /**
   * When it last lost a part with other pieces of it still beside it: that is an
   * edit of it once it stands alone or is whole again.
   */
  lostAt?: number | undefined;
  /** Whether no one typed the text it was added with: it states no value. */
  isUntyped?: boolean;
};

/** A control that came with suggestions, each of them judged since. */
export type BoundControlJudgment = {
  /** What it showed with them made. */
  suggested: string;
  /** Whether the next open would fill it from its store. */
  isFilledOnOpen: boolean;
};

/** A control an edit removed. */
export type RemovedBoundControl = {
  /** Its paragraph and `w:id`, or its text without one: where it comes back. */
  place: string;
  binding: string;
  access: "written" | "unsupported";
  /** What it showed, a prompt included. */
  shown: string;
  /** The value it stated: a prompt or a pending change states none. */
  text: string;
  /** Whether it stood outside every pending tracked change. */
  isCounted: boolean;
  /** When a part of it was deleted while it was struck. */
  lostAt?: number | undefined;
  record: BoundControlRecord;
};

/** What a session's edits mean for its bound controls. */
export type BoundControlChanges = {
  /** The record of each control an edit touched, by its key. */
  records: ReadonlyMap<string, BoundControlRecord>;
  /** The controls edits removed and did not put back. */
  removed: readonly RemovedBoundControl[];
  /** The bindings of every control that ever changed, undone changes included. */
  changedBindings: readonly string[];
};
