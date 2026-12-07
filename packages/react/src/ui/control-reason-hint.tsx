import { useCallback, useId } from "react";
import type { JSX } from "react";

import { attachControlReasonHint } from "@stll/folio-core/paged-layout/controlReasonHint";

type ControlReasonHintProps = {
  /** Why the control cannot act, in the reader's terms. */
  reason: string;
  /** The control's own name or shortcut, shown above the reason. */
  label?: string | undefined;
};

/**
 * Says why the control rendered right before it cannot act: its accessible
 * description, and a hint on hover and focus. See `attachControlReasonHint`.
 * Every gated control renders one; a `title` is never the reason.
 */
export function ControlReasonHint({
  reason,
  label,
}: ControlReasonHintProps): JSX.Element {
  const reasonId = useId();
  const attach = useCallback(
    (hint: HTMLSpanElement) => attachControlReasonHint(hint, reasonId),
    [reasonId],
  );
  return (
    <span
      ref={attach}
      className="folio-control-reason"
      aria-hidden="true"
      hidden
    >
      {label !== undefined && label !== "" && (
        <span className="folio-control-reason__label">{label}</span>
      )}
      <span id={reasonId}>{reason}</span>
    </span>
  );
}
