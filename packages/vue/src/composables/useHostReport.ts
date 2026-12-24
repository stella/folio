import { panic } from "better-result";
import { getCurrentInstance, toHandlerKey } from "vue";

type HostReport<TListener> = {
  emit: () => void;
  call: (listener: NonNullable<TListener>) => void;
};

/** Sends an event that has a declared callback to the host once. */
export const useHostReport = <TProps extends object>(props: TProps) => {
  const instance = getCurrentInstance() ?? panic("useHostReport runs in setup");
  return <TName extends keyof TProps & string>(
    name: TName,
    { emit, call }: HostReport<TProps[TName]>,
  ): void => {
    // `emit("save-failed")` calls the listener under `onSave-failed` (from an
    // object given to `v-on`) or `onSaveFailed` (`@save-failed`), and a
    // `.once` one. It leaves out:
    // - one a template spells `:on-save-failed`, which Vue hands on as the
    //   declared prop alone;
    // - every listener once the component has unmounted, while a save may
    //   still fail.
    const event = name
      .slice("on".length)
      .replaceAll(/\B[A-Z]/gu, (letter) => `-${letter}`)
      .toLowerCase();
    const given = instance.vnode.props;
    const emitted: unknown = given?.[toHandlerKey(event)] ?? given?.[name];
    const listener = props[name];
    // Decided before `emit`, whose listener may unmount the editor.
    const missed = instance.isUnmounted || emitted !== listener;
    emit();
    if (missed && listener !== undefined && listener !== null) {
      call(listener);
    }
  };
};
