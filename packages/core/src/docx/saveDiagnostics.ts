import type { SelectiveSaveDecline } from "../types/selectiveSaveDecline";

/** Save diagnostics describe fidelity fallbacks without including document content. */
export type SaveDiagnostic =
  | { type: "sourceReplayMismatch"; part: string }
  | { type: "selectiveSaveRefused"; part: string }
  | { type: "sourceReplayUnavailable"; part: string }
  /** A control bound to a value another control changed could not show it. */
  | { type: "boundControlUnmatched"; part: string }
  /** A piece an edit cut from a bound control was written without the binding. */
  | { type: "boundControlUnbound"; part: string };
export type SaveDiagnosticOptions = {
  /** The condition that declined an attempted selective write. */
  onSelectiveDecline?: ((decline: SelectiveSaveDecline) => void) | undefined;
  onDiagnostic?: ((diagnostic: SaveDiagnostic) => void) | undefined;
};
