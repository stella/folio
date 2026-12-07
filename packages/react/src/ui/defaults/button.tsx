import type { JSX } from "react/jsx-runtime";

import { cn } from "../../lib/utils";
import { ControlReasonHint } from "../control-reason-hint";
import type { FolioButtonProps } from "../folio-ui";

/**
 * Built-in, dependency-free Button used when a consumer does not inject one.
 *
 * Renders a native, accessible `<button>` honoring the `FolioButtonProps`
 * subset. The minimal default styling lives in `editor.css`
 * (`.folio-default-button*` classes, keyed off folio's `--doc-*` variables with
 * safe fallbacks) rather than inline styles, so a caller's `className` can
 * override the defaults through the normal cascade. Consumers that want
 * polished chrome inject their own design-system Button via `DocxEditor`'s
 * `components` prop. A gated Button (`disabledReason`) renders its reason as a
 * {@link ControlReasonHint}: a hint on hover and focus and the accessible
 * description.
 */
export function DefaultButton({
  variant = "default",
  size = "sm",
  className,
  children,
  disabledReason,
  ...props
}: FolioButtonProps): JSX.Element {
  // One shape in every state: a Button that becomes gated (or available)
  // under focus must stay the same element, so the hint is a sibling that
  // comes and goes beside it.
  return (
    <>
      <button
        type="button"
        className={cn(
          "folio-default-button",
          `folio-default-button--${variant}`,
          `folio-default-button--${size}`,
          className,
        )}
        {...props}
      >
        {children}
      </button>
      {disabledReason !== undefined && (
        <ControlReasonHint reason={disabledReason} />
      )}
    </>
  );
}
