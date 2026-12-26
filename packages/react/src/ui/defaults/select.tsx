import { Select as SelectPrimitive } from "@base-ui/react/select";
import type { JSX } from "react/jsx-runtime";

import { cn } from "../../lib/utils";
import type {
  FolioSelectItemProps,
  FolioSelectPopupProps,
  FolioSelectRootProps,
  FolioSelectTriggerProps,
  FolioSelectValueProps,
} from "../folio-ui";
import { usePopupDirection } from "../popupDirection";

/**
 * Built-in, dependency-light Select parts used when a consumer does not inject
 * its own. Each part wraps the matching `@base-ui/react` primitive (real
 * listbox semantics, keyboard navigation, portalled positioning) with minimal
 * styling. The default popup omits the scroll arrows and item-aligned
 * positioning of a fully styled design-system Select; consumers inject their
 * own Select via `DocxEditor`'s `components` prop for that polish.
 */

function DefaultSelectRoot(props: FolioSelectRootProps): JSX.Element {
  return <SelectPrimitive.Root {...props} />;
}

function DefaultSelectTrigger({
  className,
  children,
  size,
  ...props
}: FolioSelectTriggerProps): JSX.Element {
  return (
    <SelectPrimitive.Trigger
      className={cn("folio-default-select-trigger", className)}
      data-size={size}
      {...props}
    >
      {children}
      <SelectPrimitive.Icon className="folio-default-select-icon">
        <svg
          aria-hidden="true"
          fill="none"
          height="14"
          stroke="currentColor"
          strokeLinecap="round"
          strokeLinejoin="round"
          strokeWidth="2"
          viewBox="0 0 24 24"
          width="14"
          xmlns="http://www.w3.org/2000/svg"
        >
          <path d="m6 9 6 6 6-6" />
        </svg>
      </SelectPrimitive.Icon>
    </SelectPrimitive.Trigger>
  );
}

function DefaultSelectValue({
  className,
  ...props
}: FolioSelectValueProps): JSX.Element {
  return (
    <SelectPrimitive.Value
      className={cn("folio-default-select-value", className)}
      {...props}
    />
  );
}

function DefaultSelectPopup({
  className,
  children,
  ...props
}: FolioSelectPopupProps): JSX.Element {
  const direction = usePopupDirection();
  return (
    <SelectPrimitive.Portal>
      <SelectPrimitive.Positioner
        align="start"
        // `folio-root` re-establishes the editor root inside the body portal so
        // design tokens and the standalone stylesheet's scoped utilities apply
        // to the portalled content (and `.dark .folio-root` themes it).
        className="folio-default-select-positioner folio-root"
        side="bottom"
        sideOffset={4}
      >
        <SelectPrimitive.Popup
          className={cn("folio-default-select-popup", className)}
          dir={direction}
          {...props}
        >
          <SelectPrimitive.List>{children}</SelectPrimitive.List>
        </SelectPrimitive.Popup>
      </SelectPrimitive.Positioner>
    </SelectPrimitive.Portal>
  );
}

function DefaultSelectItem({
  className,
  children,
  ...props
}: FolioSelectItemProps): JSX.Element {
  return (
    <SelectPrimitive.Item
      className={cn("folio-default-select-item", className)}
      {...props}
    >
      <SelectPrimitive.ItemText>{children}</SelectPrimitive.ItemText>
    </SelectPrimitive.Item>
  );
}

export const DefaultSelect: {
  Root: typeof DefaultSelectRoot;
  Trigger: typeof DefaultSelectTrigger;
  Value: typeof DefaultSelectValue;
  Popup: typeof DefaultSelectPopup;
  Item: typeof DefaultSelectItem;
} = {
  Root: DefaultSelectRoot,
  Trigger: DefaultSelectTrigger,
  Value: DefaultSelectValue,
  Popup: DefaultSelectPopup,
  Item: DefaultSelectItem,
};
