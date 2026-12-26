import type { SelectiveSaveDecline } from "../types/selectiveSaveDecline";

/** Save diagnostics describe fidelity fallbacks without including document content. */
export type SaveDiagnostic =
  | { type: "sourceReplayMismatch"; part: string }
  | { type: "selectiveSaveRefused"; part: string }
  | { type: "sourceReplayUnavailable"; part: string }
  /**
   * A control bound to a value another control changed keeps its own content:
   * it holds a pending tracked change, or has no one place for the value.
   */
  | { type: "boundControlUnmatched"; part: string }
  /**
   * The value of an edited bound control reached no store: its binding names
   * no node folio can write, or the control is of a kind it does not write.
   */
  | { type: "boundControlUnwritten"; part: string }
  /**
   * Accepting a suggestion in a bound control replaced the value an edit gave
   * another control on the same node: the decision is the later edit.
   */
  | { type: "boundControlReplaced"; part: string }
  /** A piece split off a bound control that stays was written without the binding. */
  | { type: "boundControlUnbound"; part: string };
export type SaveDiagnosticOptions = {
  /** The condition that declined an attempted selective write. */
  onSelectiveDecline?: ((decline: SelectiveSaveDecline) => void) | undefined;
  onDiagnostic?: ((diagnostic: SaveDiagnostic) => void) | undefined;
};
