import { Popover as PopoverPrimitive } from "@base-ui/react/popover";
import type { JSX } from "react/jsx-runtime";

import { cn } from "../../lib/utils";
import type {
  FolioPopoverCloseProps,
  FolioPopoverPopupProps,
  FolioPopoverRootProps,
  FolioPopoverTriggerProps,
} from "../folio-ui";
import { usePopupDirection } from "../popupDirection";

/**
 * Built-in, dependency-light Popover parts used when a consumer does not inject
 * its own. Each part wraps the matching `@base-ui/react` primitive (real focus
 * management, portalling, and collision-aware positioning) with minimal
 * styling. Consumers inject a polished Popover via `DocxEditor`'s `components`
 * prop.
 */

function DefaultPopoverRoot(props: FolioPopoverRootProps): JSX.Element {
  return <PopoverPrimitive.Root {...props} />;
}

function DefaultPopoverTrigger(props: FolioPopoverTriggerProps): JSX.Element {
  return <PopoverPrimitive.Trigger {...props} />;
}

function DefaultPopoverPopup({
  className,
  children,
  side = "bottom",
  align = "center",
  sideOffset = 4,
  alignOffset = 0,
  ...props
}: FolioPopoverPopupProps): JSX.Element {
  const direction = usePopupDirection();
  return (
    <PopoverPrimitive.Portal>
      <PopoverPrimitive.Positioner
        align={align}
        alignOffset={alignOffset}
        // `folio-root` re-establishes the editor root inside the body portal so
        // design tokens and the standalone stylesheet's scoped utilities apply
        // to the portalled content (and `.dark .folio-root` themes it).
        className="folio-default-popover-positioner folio-root"
        side={side}
        sideOffset={sideOffset}
      >
        <PopoverPrimitive.Popup
          className={cn("folio-default-popover-popup", className)}
          dir={direction}
          {...props}
        >
          {children}
        </PopoverPrimitive.Popup>
      </PopoverPrimitive.Positioner>
    </PopoverPrimitive.Portal>
  );
}

function DefaultPopoverClose(props: FolioPopoverCloseProps): JSX.Element {
  return <PopoverPrimitive.Close {...props} />;
}

export const DefaultPopover: {
  Root: typeof DefaultPopoverRoot;
  Trigger: typeof DefaultPopoverTrigger;
  Popup: typeof DefaultPopoverPopup;
  Close: typeof DefaultPopoverClose;
} = {
  Root: DefaultPopoverRoot,
  Trigger: DefaultPopoverTrigger,
  Popup: DefaultPopoverPopup,
  Close: DefaultPopoverClose,
};
