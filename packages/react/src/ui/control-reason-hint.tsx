import { useEffect, useId, useRef, useState } from "react";
import type { JSX, SyntheticEvent } from "react";
import { createPortal } from "react-dom";

import { attachControlReasonHint } from "@stll/folio-core/paged-layout/controlReasonHint";

type ControlReasonHintProps = {
  /** Why the control cannot act, in the reader's terms. */
  reason: string;
  /** The control's own name or shortcut, shown above the reason. */
  label?: string | undefined;
};

/**
 * React events bubble through a portal to the control's ancestors: a press on
 * the hint must not reach the control (or report an edit attempt).
 */
const stopAtHint = (event: SyntheticEvent) => event.stopPropagation();

/**
 * Says why the control it is rendered inside cannot act: the control's
 * accessible description, and a hint on hover, focus and touch. Only an empty
 * marker stays inside the control; after mount the hint is portaled into the
 * body of the marker's own document (so a server render emits only the
 * marker). See `attachControlReasonHint`. Every gated control renders one; a
 * `title` is never the reason.
 */
export function ControlReasonHint({
  reason,
  label,
}: ControlReasonHintProps): JSX.Element {
  const reasonId = useId();
  const markerRef = useRef<HTMLSpanElement>(null);
  const hintRef = useRef<HTMLSpanElement>(null);
  const [body, setBody] = useState<HTMLElement | null>(null);
  useEffect(() => {
    setBody(markerRef.current?.ownerDocument.body ?? null);
  }, []);
  useEffect(() => {
    // The hint exists once the portal into `body` has mounted.
    const control = markerRef.current?.parentElement;
    const hint = hintRef.current;
    if (body === null || control === null || control === undefined) {
      return undefined;
    }
    if (hint === null) return undefined;
    return attachControlReasonHint({ control, hint, reasonId });
  }, [body, reasonId]);
  return (
    <>
      <span ref={markerRef} hidden />
      {body !== null &&
        createPortal(
          // Inside `.folio-root` the standalone stylesheet's scoped rules
          // reach the hint; its colours come from the control (see core).
          <span
            className="folio-root"
            style={{ display: "contents" }}
            onClick={stopAtHint}
            onMouseDown={stopAtHint}
            onPointerDown={stopAtHint}
          >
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
          body,
        )}
    </>
  );
}
