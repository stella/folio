import { useId, useLayoutEffect, useRef } from "react";
import type { JSX } from "react";
import { createPortal } from "react-dom";

import { attachControlReasonHint } from "@stll/folio-core/paged-layout/controlReasonHint";

type ControlReasonHintProps = {
  /** Why the control cannot act, in the reader's terms. */
  reason: string;
  /** The control's own name or shortcut, shown above the reason. */
  label?: string | undefined;
};

/**
 * Says why the control it is rendered inside cannot act: the control's
 * accessible description, and a hint on hover, focus and touch. Only an empty
 * marker stays inside the control; the hint is portaled to `document.body`.
 * See `attachControlReasonHint`. Every gated control renders one; a `title`
 * is never the reason.
 */
export function ControlReasonHint({
  reason,
  label,
}: ControlReasonHintProps): JSX.Element {
  const reasonId = useId();
  const markerRef = useRef<HTMLSpanElement>(null);
  const hintRef = useRef<HTMLSpanElement>(null);
  useLayoutEffect(() => {
    const control = markerRef.current?.parentElement;
    const hint = hintRef.current;
    if (control === null || control === undefined || hint === null) {
      return undefined;
    }
    return attachControlReasonHint({ control, hint, reasonId });
  }, [reasonId]);
  return (
    <>
      <span ref={markerRef} hidden />
      {createPortal(
        // Inside `.folio-root` the hint reads the editor's theme variables.
        <span className="folio-root" style={{ display: "contents" }}>
          <span
            ref={hintRef}
            className="folio-control-reason"
            aria-hidden="true"
            hidden
          >
            {label !== undefined && label !== "" && (
              <span className="folio-control-reason__label">{label}</span>
            )}
            <span id={reasonId}>{reason}</span>
          </span>
        </span>,
        document.body,
      )}
    </>
  );
}
