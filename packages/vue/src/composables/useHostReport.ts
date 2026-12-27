import { panic } from "better-result";
import {
  callWithAsyncErrorHandling,
  camelize,
  getCurrentInstance,
  toHandlerKey,
} from "vue";

type HostListener = Parameters<typeof callWithAsyncErrorHandling>[0];

/** `ErrorCodes.COMPONENT_EVENT_HANDLER`; the enum is no value before Vue 3.4. */
const COMPONENT_EVENT_HANDLER = 6;

const isHostListener = (value: unknown): value is HostListener =>
  typeof value === "function" || Array.isArray(value);

/** Whether the host listens to an event now, however it spells the listener. */
export const useHostListens = () => {
  const instance =
    getCurrentInstance() ?? panic("useHostListens runs in setup");
  return (event: string): boolean => {
    const given: Record<string, unknown> = instance.vnode.props ?? {};
    const key = toHandlerKey(camelize(event));
    return [key, `${key}Once`, toHandlerKey(event), `on-${event}`].some(
      (name) => isHostListener(given[name]),
    );
  };
};

/**
 * Sends an event that has a declared callback to the host, once to each
 * listener. It adds to `emit` what that leaves out: a listener a template
 * spells `:on-save-failed`, and every listener once the component has
 * unmounted, while a save may still fail.
 */
export const useHostReport = () => {
  const instance = getCurrentInstance() ?? panic("useHostReport runs in setup");
  const heardOnce = new Set<string>();
  const callHost = (listener: unknown, args: unknown[]): void => {
    if (isHostListener(listener)) {
      callWithAsyncErrorHandling(
        listener,
        instance,
        COMPONENT_EVENT_HANDLER,
        args,
      );
    }
  };
  return (event: string, args: unknown[], emit: () => void): void => {
    // Read from what the host gave last. The declared prop is no source: Vue
    // does not update a prop that is also the listener of a declared event.
    const given: Record<string, unknown> = instance.vnode.props ?? {};
    const listenerKey = toHandlerKey(camelize(event));
    const once = given[`${listenerKey}Once`];
    if (instance.isUnmounted) {
      callHost(given[toHandlerKey(event)] ?? given[listenerKey], args);
      if (!heardOnce.has(event)) {
        heardOnce.add(event);
        callHost(once, args);
      }
    } else {
      if (once !== undefined) {
        heardOnce.add(event);
      }
      emit();
    }
    callHost(given[`on-${event}`], args);
  };
};
