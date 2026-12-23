/**
 * The declared callback props that `emit` leaves uncalled.
 */

import { panic } from "better-result";
import { getCurrentInstance } from "vue";

/**
 * `emit("error")` calls the listener a host gave as `onError` (`@error`,
 * `:onError`) and its `.once` one, but not:
 *
 * - one a template spells `:on-error`, which Vue hands on as the declared prop
 *   alone;
 * - any listener once the component has unmounted, while a save may still fail.
 *
 * Returns the declared callback in those two cases, for the caller to call
 * after `emit`, and nothing when `emit` has called it already.
 */
export const useMissedListener = <TProps extends object>(props: TProps) => {
  const instance =
    getCurrentInstance() ?? panic("useMissedListener runs in setup");
  return <TName extends keyof TProps & string>(
    name: TName,
  ): TProps[TName] | undefined => {
    const listener = props[name];
    const emitCallsIt =
      !instance.isUnmounted && instance.vnode.props?.[name] === listener;
    return emitCallsIt ? undefined : listener;
  };
};
