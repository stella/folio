import { Menu as MenuPrimitive } from "@base-ui/react/menu";
import type { JSX } from "react/jsx-runtime";

import { cn } from "../../lib/utils";
import type {
  FolioMenuCheckboxItemProps,
  FolioMenuGroupLabelProps,
  FolioMenuGroupProps,
  FolioMenuItemProps,
  FolioMenuPopupProps,
  FolioMenuRootProps,
  FolioMenuSeparatorProps,
  FolioMenuTriggerProps,
} from "../folio-ui";
import { usePopupDirection } from "../popupDirection";

/**
 * Built-in, dependency-light Menu parts used when a consumer does not inject
 * its own. Each part wraps the matching `@base-ui/react` primitive (real
 * keyboard navigation, portalling, collision-aware positioning) with minimal
 * styling. Consumers inject a polished Menu via `DocxEditor`'s `components`
 * prop.
 */

function DefaultMenuRoot(props: FolioMenuRootProps): JSX.Element {
  return <MenuPrimitive.Root {...props} />;
}

function DefaultMenuTrigger({
  nativeButton = true,
  ...props
}: FolioMenuTriggerProps): JSX.Element {
  return <MenuPrimitive.Trigger nativeButton={nativeButton} {...props} />;
}

function DefaultMenuPopup({
  className,
  children,
  align = "center",
  side = "bottom",
  sideOffset = 4,
  alignOffset,
  ...props
}: FolioMenuPopupProps): JSX.Element {
  const direction = usePopupDirection();
  return (
    <MenuPrimitive.Portal>
      <MenuPrimitive.Positioner
        align={align}
        alignOffset={alignOffset}
        // `folio-root` re-establishes the editor root inside the body portal so
        // design tokens and the standalone stylesheet's scoped utilities apply
        // to the portalled content (and `.dark .folio-root` themes it).
        className="folio-default-menu-positioner folio-root"
        side={side}
        sideOffset={sideOffset}
      >
        <MenuPrimitive.Popup
          className={cn("folio-default-menu-popup", className)}
          dir={direction}
          {...props}
        >
          {children}
        </MenuPrimitive.Popup>
      </MenuPrimitive.Positioner>
    </MenuPrimitive.Portal>
  );
}

function DefaultMenuItem({
  className,
  ...props
}: FolioMenuItemProps): JSX.Element {
  return (
    <MenuPrimitive.Item
      className={cn("folio-default-menu-item", className)}
      {...props}
    />
  );
}

function DefaultMenuCheckboxItem({
  className,
  children,
  ...props
}: FolioMenuCheckboxItemProps): JSX.Element {
  return (
    <MenuPrimitive.CheckboxItem
      className={cn("folio-default-menu-checkbox-item", className)}
      {...props}
    >
      <MenuPrimitive.CheckboxItemIndicator className="folio-default-menu-checkbox-indicator">
        <svg
          aria-hidden="true"
          fill="none"
          height="14"
          stroke="currentColor"
          strokeLinecap="round"
          strokeLinejoin="round"
          strokeWidth="3"
          viewBox="0 0 24 24"
          width="14"
          xmlns="http://www.w3.org/2000/svg"
        >
          <path d="M5.252 12.7 10.2 18.63 18.748 5.37" />
        </svg>
      </MenuPrimitive.CheckboxItemIndicator>
      <span>{children}</span>
    </MenuPrimitive.CheckboxItem>
  );
}

function DefaultMenuGroup(props: FolioMenuGroupProps): JSX.Element {
  return <MenuPrimitive.Group {...props} />;
}

function DefaultMenuGroupLabel({
  className,
  ...props
}: FolioMenuGroupLabelProps): JSX.Element {
  return (
    <MenuPrimitive.GroupLabel
      className={cn("folio-default-menu-group-label", className)}
      {...props}
    />
  );
}

function DefaultMenuSeparator({
  className,
  ...props
}: FolioMenuSeparatorProps): JSX.Element {
  return (
    <MenuPrimitive.Separator
      className={cn("folio-default-menu-separator", className)}
      {...props}
    />
  );
}

export const DefaultMenu: {
  Root: typeof DefaultMenuRoot;
  Trigger: typeof DefaultMenuTrigger;
  Popup: typeof DefaultMenuPopup;
  Item: typeof DefaultMenuItem;
  CheckboxItem: typeof DefaultMenuCheckboxItem;
  Group: typeof DefaultMenuGroup;
  GroupLabel: typeof DefaultMenuGroupLabel;
  Separator: typeof DefaultMenuSeparator;
} = {
  Root: DefaultMenuRoot,
  Trigger: DefaultMenuTrigger,
  Popup: DefaultMenuPopup,
  Item: DefaultMenuItem,
  CheckboxItem: DefaultMenuCheckboxItem,
  Group: DefaultMenuGroup,
  GroupLabel: DefaultMenuGroupLabel,
  Separator: DefaultMenuSeparator,
};
