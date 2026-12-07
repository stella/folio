import { useContext } from "react";
import type {
  ComponentProps,
  ComponentType,
  CSSProperties,
  JSX,
  ReactElement,
  ReactNode,
  RefAttributes,
  RefObject,
} from "react";

import type { Checkbox as CheckboxPrimitive } from "@base-ui/react/checkbox";
import type { Dialog as DialogPrimitive } from "@base-ui/react/dialog";
import type { Menu as MenuPrimitive } from "@base-ui/react/menu";
import type { Popover as PopoverPrimitive } from "@base-ui/react/popover";
import type { Select as SelectPrimitive } from "@base-ui/react/select";

import { DefaultButton } from "./defaults/button";
import { DefaultDatePickerPopover } from "./defaults/date-picker-popover";
import { DefaultOutlineRail } from "./defaults/outline-rail";
import {
  FolioUIOverridesContext,
  FolioUIOverridesProvider,
} from "./folio-ui-context";
import { lazyPart } from "./lazy-defaults";

/**
 * Folio chrome (toolbars, dialogs, pickers, find/replace) renders UI primitives
 * that a consumer can override with its own design system. Each entry in
 * {@link FolioUIComponents} is a React component (or a part-object of compound
 * sub-components) folio's chrome renders; the contract grows as more primitives
 * are decoupled from a hard design-system dependency.
 *
 * Compound primitives (Dialog, Select, Menu, Popover) are modeled as
 * part-objects: a typed record of their sub-parts (`Root`, `Popup`, …). Chrome
 * destructures the parts it needs from {@link useFolioUI}; the part shape keeps
 * one key per primitive in the contract and lets the app inject a flat
 * design-system module as a small adapter object. Each part's props are the
 * subset of the underlying `@base-ui/react` part's props folio relies on, so an
 * external component (which accepts a superset) stays assignable as an override.
 *
 * Standalone folio uses {@link DEFAULT_COMPONENTS} (built on `@base-ui/react`,
 * the neutral primitive the app design system also wraps); consumers inject
 * overrides through `DocxEditor`'s `components` prop. The defaults built on
 * `@base-ui/react` load on first use (`lazy-defaults.tsx`): until then a part
 * suspends to the nearest Suspense boundary, and an injected component never
 * waits for them.
 */

// ============================================================================
// Button
// ============================================================================

/**
 * The Button prop subset folio's chrome actually relies on. `variant` and
 * `size` are deliberately narrow string-literal unions: each is a subset of the
 * design-system Button's options so an external Button stays assignable as an
 * override. Native attributes are picked from `<button>` so their types match
 * exactly. A Button is either available ({@link FolioButtonAvailableProps}) or
 * gated ({@link FolioButtonGatedProps}); only a gated one has a reason.
 */
export type FolioButtonProps = Pick<
  ComponentProps<"button">,
  | "onClick"
  | "onMouseDown"
  | "onKeyDown"
  | "className"
  | "type"
  | "aria-label"
  | "aria-pressed"
  | "children"
> & {
  variant?: "default" | "ghost";
  size?: "sm" | "xs" | "icon-xs";
} & (FolioButtonAvailableProps | FolioButtonGatedProps);

/**
 * A Button that acts on press, or that is natively `disabled` because it has
 * nothing to act on. `title` is its name or shortcut, never a reason.
 */
export type FolioButtonAvailableProps = Pick<
  ComponentProps<"button">,
  "disabled" | "title"
> & {
  "aria-disabled"?: never;
  disabledReason?: never;
};

/**
 * A Button that cannot act now, for a reason the reader can do something
 * about (a read-only document). It stays focusable and hoverable
 * (`aria-disabled`, never native `disabled`), and its presses still reach
 * `onClick` and `onKeyDown`, which folio wires to report the attempt instead
 * of acting, so the Button must not swallow them. The Button shows
 * `disabledReason` on hover and focus and makes it the accessible
 * description (`aria-describedby`); a `title` is never the reason.
 */
export type FolioButtonGatedProps = {
  "aria-disabled": true;
  disabledReason: string;
  disabled?: never;
  title?: never;
};

// ============================================================================
// Dialog
// ============================================================================

export type FolioDialogRootProps = Pick<
  DialogPrimitive.Root.Props,
  "open" | "onOpenChange"
> & {
  children?: ReactNode;
};
export type FolioDialogPortalProps = { children?: ReactNode };
export type FolioDialogBackdropProps = { className?: string };
export type FolioDialogPopupProps = {
  className?: string;
  children?: ReactNode;
};
export type FolioDialogTitleProps = {
  className?: string;
  children?: ReactNode;
};
export type FolioDialogCloseProps = {
  className?: string;
  children?: ReactNode;
};

export type FolioDialog = {
  Root: ComponentType<FolioDialogRootProps>;
  Portal: ComponentType<FolioDialogPortalProps>;
  Backdrop: ComponentType<FolioDialogBackdropProps>;
  Popup: ComponentType<FolioDialogPopupProps>;
  Title: ComponentType<FolioDialogTitleProps>;
  Close: ComponentType<FolioDialogCloseProps>;
};

// ============================================================================
// Select
// ============================================================================

export type FolioSelectRootProps = Pick<
  SelectPrimitive.Root.Props<string>,
  "value" | "onValueChange" | "disabled" | "items"
> & { children?: ReactNode };
export type FolioSelectTriggerProps = Pick<
  SelectPrimitive.Trigger.Props,
  "style" | "aria-label"
> & {
  className?: string;
  children?: ReactNode;
  size?: "sm" | "default" | "lg";
};
export type FolioSelectValueProps = Pick<
  SelectPrimitive.Value.Props,
  "placeholder"
> & {
  className?: string;
  children?: ReactNode;
};
export type FolioSelectPopupProps = {
  className?: string;
  children?: ReactNode;
};
export type FolioSelectItemProps = Pick<SelectPrimitive.Item.Props, "value"> & {
  className?: string;
  children?: ReactNode;
};

export type FolioSelect = {
  Root: ComponentType<FolioSelectRootProps>;
  Trigger: ComponentType<FolioSelectTriggerProps>;
  Value: ComponentType<FolioSelectValueProps>;
  Popup: ComponentType<FolioSelectPopupProps>;
  Item: ComponentType<FolioSelectItemProps>;
};

// ============================================================================
// Menu
// ============================================================================

export type FolioMenuRootProps = { children?: ReactNode };
export type FolioMenuTriggerProps = Pick<
  MenuPrimitive.Trigger.Props,
  "render" | "disabled" | "type" | "aria-label" | "onMouseDown"
> & {
  className?: string;
  children?: ReactNode;
  nativeButton?: boolean;
};
export type FolioMenuPopupProps = {
  className?: string;
  children?: ReactNode;
  align?: MenuPrimitive.Positioner.Props["align"];
  side?: MenuPrimitive.Positioner.Props["side"];
  sideOffset?: MenuPrimitive.Positioner.Props["sideOffset"];
  alignOffset?: MenuPrimitive.Positioner.Props["alignOffset"];
};
export type FolioMenuItemProps = Pick<MenuPrimitive.Item.Props, "onClick"> & {
  className?: string;
  children?: ReactNode;
};
export type FolioMenuCheckboxItemProps = Pick<
  MenuPrimitive.CheckboxItem.Props,
  "checked" | "onCheckedChange"
> & {
  className?: string;
  children?: ReactNode;
};
export type FolioMenuGroupProps = { children?: ReactNode };
export type FolioMenuGroupLabelProps = {
  className?: string;
  children?: ReactNode;
};
export type FolioMenuSeparatorProps = { className?: string };

export type FolioMenu = {
  Root: ComponentType<FolioMenuRootProps>;
  Trigger: ComponentType<FolioMenuTriggerProps>;
  Popup: ComponentType<FolioMenuPopupProps>;
  Item: ComponentType<FolioMenuItemProps>;
  CheckboxItem: ComponentType<FolioMenuCheckboxItemProps>;
  Group: ComponentType<FolioMenuGroupProps>;
  GroupLabel: ComponentType<FolioMenuGroupLabelProps>;
  Separator: ComponentType<FolioMenuSeparatorProps>;
};

// ============================================================================
// Popover
// ============================================================================

export type FolioPopoverRootProps = { children?: ReactNode };
export type FolioPopoverTriggerProps = Pick<
  PopoverPrimitive.Trigger.Props,
  "disabled" | "render" | "aria-label"
> & {
  className?: string;
  children?: ReactNode;
  "data-testid"?: string;
};
export type FolioPopoverPopupProps = Pick<
  PopoverPrimitive.Popup.Props,
  "onMouseDown"
> & {
  className?: string;
  children?: ReactNode;
  side?: PopoverPrimitive.Positioner.Props["side"];
  align?: PopoverPrimitive.Positioner.Props["align"];
  sideOffset?: PopoverPrimitive.Positioner.Props["sideOffset"];
  alignOffset?: PopoverPrimitive.Positioner.Props["alignOffset"];
};
export type FolioPopoverCloseProps = Pick<
  PopoverPrimitive.Close.Props,
  "render"
> & {
  className?: string;
  children?: ReactNode;
};

export type FolioPopover = {
  Root: ComponentType<FolioPopoverRootProps>;
  Trigger: ComponentType<FolioPopoverTriggerProps>;
  Popup: ComponentType<FolioPopoverPopupProps>;
  Close: ComponentType<FolioPopoverCloseProps>;
};

// ============================================================================
// Input / Checkbox (single primitives)
// ============================================================================

export type FolioInputProps = Omit<
  ComponentProps<"input">,
  "size" | "ref" | "style"
> &
  RefAttributes<HTMLInputElement> & {
    style?: CSSProperties;
    size?: "sm" | "default" | "lg" | number;
    nativeInput?: boolean;
  };

export type FolioCheckboxProps = Pick<
  CheckboxPrimitive.Root.Props,
  "checked" | "onCheckedChange"
> & { className?: string };

// ============================================================================
// ColorPicker
// ============================================================================

/**
 * A color preset rendered as a swatch in the picker. Mirrors the design
 * system's preset shape so an external ColorPicker stays assignable as an
 * override; `color` is the optional CSS color for the swatch (falls back to
 * `#${value}`), and `value` is what `onSelect` emits.
 */
export type ColorPreset = {
  label: string;
  value: string;
  color?: string;
};

/**
 * The ColorPicker prop subset folio's chrome relies on. The picker opens a
 * popover from `trigger`, exposing the `presets` plus a custom-color
 * input; `onSelect` fires with a preset value or a 6-char hex (no `#`), and
 * `onClear` clears the color. The design-system ColorPicker accepts a superset
 * (placement, expansion, className) so it stays assignable as an override.
 */
export type FolioColorPickerProps = {
  value?: string | undefined;
  onSelect?: (value: string) => void;
  onClear?: () => void;
  presets?: ColorPreset[];
  columns?: number;
  /**
   * One native `<button>` element that becomes the popover trigger itself. It
   * must accept and forward props and a ref, so the picker never wraps it in a
   * second, unnamed button.
   */
  trigger: ReactElement;
};

// ============================================================================
// DatePickerPopover
// ============================================================================

/**
 * The DatePickerPopover prop subset folio's chrome relies on. `value` accepts
 * an ISO string, a `Date`, or `null`; `onChange` emits an ISO `yyyy-mm-dd`
 * string (or `null` when cleared). The design-system picker accepts a superset
 * (locale, min/max, overdue styling) so it stays assignable as an override.
 */
export type FolioDatePickerPopoverProps = {
  value: string | Date | null;
  onChange: (value: string | null) => void;
  clearLabel?: string;
  defaultOpen?: boolean;
  showIcon?: boolean;
};

// ============================================================================
// OutlineRail
// ============================================================================

/**
 * One entry in the document outline. Mirrors the design system's item shape so
 * an external OutlineRail stays assignable as an override.
 */
export type OutlineItem = {
  id: string;
  label: string;
  /** Nesting depth; drives indent + tick taper. */
  level: number;
  /** Optional trailing annotation in the panel (e.g. a page number). */
  meta?: string;
  /** Optional CSS custom-property name colouring this entry. */
  color?: string;
};

/**
 * How the editor lays out the outline it hands to the rail: `panel` is a list
 * of headings filling the outline column or drawer, `rail` a slim strip of
 * heading ticks beside the page (the editor's `medium` width tier).
 */
export type OutlineRailPresentation = "panel" | "rail";

/**
 * The OutlineRail prop subset folio's chrome relies on. The rail resolves each
 * item's vertical position via `resolvePct` and navigates via `onJump` (both
 * receive the resolved scroll container). `activeId` controls the highlighted
 * entry. The design-system rail accepts a superset so it stays assignable as an
 * override.
 *
 * The editor owns where the outline sits: it mounts the rail inside the
 * outline column, rail or drawer (with the header and toggles around it), so a
 * rail fills its parent rather than positioning itself. `topOffset` is 0 and
 * `panelWidth` is the width of that container.
 */
export type FolioOutlineRailProps = {
  items: OutlineItem[];
  scrollContainerRef: RefObject<HTMLElement | null>;
  resolvePct: (id: string, container: HTMLElement) => number | null;
  onJump: (id: string, container: HTMLElement) => void;
  activeId?: string | null;
  topOffset?: number;
  panelWidth?: number;
  ariaLabel?: string;
  /** How the editor lays the outline out (default `panel`). */
  presentation?: OutlineRailPresentation;
};

// ============================================================================
// Contract + context
// ============================================================================

export type FolioUIComponents = {
  Button: ComponentType<FolioButtonProps>;
  Dialog: FolioDialog;
  Select: FolioSelect;
  Menu: FolioMenu;
  Popover: FolioPopover;
  Input: ComponentType<FolioInputProps>;
  Checkbox: ComponentType<FolioCheckboxProps>;
  ColorPicker: ComponentType<FolioColorPickerProps>;
  DatePickerPopover: ComponentType<FolioDatePickerPopoverProps>;
  OutlineRail: ComponentType<FolioOutlineRailProps>;
};

export const DEFAULT_COMPONENTS: FolioUIComponents = {
  Button: DefaultButton,
  Dialog: {
    Root: lazyPart(({ DefaultDialog }) => DefaultDialog.Root),
    Portal: lazyPart(({ DefaultDialog }) => DefaultDialog.Portal),
    Backdrop: lazyPart(({ DefaultDialog }) => DefaultDialog.Backdrop),
    Popup: lazyPart(({ DefaultDialog }) => DefaultDialog.Popup),
    Title: lazyPart(({ DefaultDialog }) => DefaultDialog.Title),
    Close: lazyPart(({ DefaultDialog }) => DefaultDialog.Close),
  },
  Select: {
    Root: lazyPart(({ DefaultSelect }) => DefaultSelect.Root),
    Trigger: lazyPart(({ DefaultSelect }) => DefaultSelect.Trigger),
    Value: lazyPart(({ DefaultSelect }) => DefaultSelect.Value),
    Popup: lazyPart(({ DefaultSelect }) => DefaultSelect.Popup),
    Item: lazyPart(({ DefaultSelect }) => DefaultSelect.Item),
  },
  Menu: {
    Root: lazyPart(({ DefaultMenu }) => DefaultMenu.Root),
    Trigger: lazyPart(({ DefaultMenu }) => DefaultMenu.Trigger),
    Popup: lazyPart(({ DefaultMenu }) => DefaultMenu.Popup),
    Item: lazyPart(({ DefaultMenu }) => DefaultMenu.Item),
    CheckboxItem: lazyPart(({ DefaultMenu }) => DefaultMenu.CheckboxItem),
    Group: lazyPart(({ DefaultMenu }) => DefaultMenu.Group),
    GroupLabel: lazyPart(({ DefaultMenu }) => DefaultMenu.GroupLabel),
    Separator: lazyPart(({ DefaultMenu }) => DefaultMenu.Separator),
  },
  Popover: {
    Root: lazyPart(({ DefaultPopover }) => DefaultPopover.Root),
    Trigger: lazyPart(({ DefaultPopover }) => DefaultPopover.Trigger),
    Popup: lazyPart(({ DefaultPopover }) => DefaultPopover.Popup),
    Close: lazyPart(({ DefaultPopover }) => DefaultPopover.Close),
  },
  Input: lazyPart(({ DefaultInput }) => DefaultInput),
  Checkbox: lazyPart(({ DefaultCheckbox }) => DefaultCheckbox),
  ColorPicker: lazyPart(({ DefaultColorPicker }) => DefaultColorPicker),
  DatePickerPopover: DefaultDatePickerPopover,
  OutlineRail: DefaultOutlineRail,
};

/**
 * Merge a consumer's partial overrides over the built-in defaults: every key is
 * present (defaults fill the gaps), and each provided override wins. Pure, so
 * the resolution contract is unit-tested independently of React.
 */
export function resolveFolioComponents(
  components?: Partial<FolioUIComponents>,
): FolioUIComponents {
  return components
    ? { ...DEFAULT_COMPONENTS, ...components }
    : DEFAULT_COMPONENTS;
}

export function FolioUIProvider({
  components,
  children,
}: {
  components?: Partial<FolioUIComponents> | undefined;
  children: ReactNode;
}): JSX.Element {
  return (
    <FolioUIOverridesProvider components={components}>
      {children}
    </FolioUIOverridesProvider>
  );
}

export function useFolioUI(): FolioUIComponents {
  const overrides = useContext(FolioUIOverridesContext);
  return resolveFolioComponents(overrides);
}
