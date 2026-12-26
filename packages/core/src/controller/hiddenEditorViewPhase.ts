/**
 * Whether the hidden editor's view is open to input and calls, or what its
 * manager is doing to it. In every phase but `open` the view may still react
 * (a blur, a restored state, a plugin's own teardown), and nothing it does may
 * reach the session, the room or the host.
 */
export type HiddenEditorViewPhase =
  | { type: "open" }
  /**
   * The view's plugins open; the manager does not have the view yet. What the
   * host asks for meanwhile waits in `request`, a close before a sync.
   */
  | { type: "mounting"; request: "none" | "sync" | "close" }
  /** An open composition ends without its text. */
  | { type: "droppingComposition" }
  /** The focus goes to the host before the view does. */
  | { type: "movingFocus" }
  /**
   * The view goes. `replaced`: its session goes with it, whose document
   * another one replaced and nobody may read any longer.
   */
  | { type: "destroying"; cause: "closed" | "replaced" };

export type HiddenEditorViewPhaseOwner = {
  read: () => HiddenEditorViewPhase;
  /** Whether the manager is at work on the view: any phase but `open`. */
  isHeld: () => boolean;
  /**
   * Hold the view in `phase` while `work` runs. The phase around it is back
   * when `work` returns or throws, so holds nest.
   */
  during: <T>(
    phase: Exclude<HiddenEditorViewPhase, { type: "open" }>,
    work: () => T,
  ) => T;
};

/** The phase of one manager's view; `during` is its only writer. */
export const createHiddenEditorViewPhase = (): HiddenEditorViewPhaseOwner => {
  let current: HiddenEditorViewPhase = { type: "open" };
  return {
    read: () => current,
    isHeld: () => current.type !== "open",
    during: (phase, work) => {
      const outer = current;
      current = phase;
      try {
        return work();
      } finally {
        current = outer;
      }
    },
  };
};
