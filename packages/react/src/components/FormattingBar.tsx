/**
 * The toolbar a host places by itself. folio's own editor draws the same bar
 * with more tools (`EditorBar`); their types stay out of this file, whose
 * declarations are public.
 */

import type { CSSProperties, JSX, ReactNode } from "react";

import { EditorBar } from "./EditorBar";
import type { ToolbarProps } from "./toolbarPrimitives";

/** The switch between editing and suggesting. */
export type TrackingModeControl = {
  isSuggesting: boolean;
  /** Null where the mode is fixed: it is named, with nothing to choose. */
  onSuggestingChange: ((isSuggesting: boolean) => void) | null;
};

export type FormattingBarProps = {
  /** Host tools. Without room they stand in the "…" popup like any other. */
  children?: ReactNode;
  /** Omit it where the reader may not change how edits are recorded. */
  trackingMode?: TrackingModeControl | undefined;
  /** Display label for the style picker when the backing document is hydrating. */
  stylePickerLabel?: string | undefined;
  /** Computed preview style for the hydrating style picker label. */
  stylePickerLabelStyle?: CSSProperties | undefined;
} & ToolbarProps;

export function FormattingBar(props: FormattingBarProps): JSX.Element {
  return <EditorBar {...props} />;
}
