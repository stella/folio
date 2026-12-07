/**
 * The built-in primitives that wrap `@base-ui/react`. Nothing imports this
 * module statically: `lazy-defaults.tsx` loads it on first use, so an editor
 * that never opens a dialog, menu, popover or select (or that injects its own)
 * never loads `@base-ui/react`.
 */
export { DefaultCheckbox } from "./checkbox";
export { DefaultColorPicker } from "./color-picker";
export { DefaultDialog } from "./dialog";
export { DefaultInput } from "./input";
export { DefaultMenu } from "./menu";
export { DefaultPopover } from "./popover";
export { DefaultSelect } from "./select";
