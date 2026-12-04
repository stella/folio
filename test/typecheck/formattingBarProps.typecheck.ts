import type { ToolbarProps as ReactToolbarProps } from "../../packages/react/src/components/toolbarPrimitives";
import type { FormattingBarProps as VueFormattingBarProps } from "../../packages/vue/src/components/FormattingBar.types";

// Compiled by typecheck:tooling; never executed. check:parity-contract pairs
// the Vue bar's prop names with React's; this binds their types. A prop both
// adapters share must have the same type in each, so a host moving between
// them (or a reviewer reading one) meets one contract.

type Equal<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2
    ? true
    : false;

// Vue's bar reads a narrower selection and its own style-option shape.
type VueOwnShape = "currentFormatting" | "documentStyles";
type SharedProp = Exclude<keyof VueFormattingBarProps, VueOwnShape>;

export const sharedFormattingBarPropsMatch = true satisfies Equal<
  Pick<VueFormattingBarProps, SharedProp>,
  Pick<ReactToolbarProps, SharedProp>
>;
