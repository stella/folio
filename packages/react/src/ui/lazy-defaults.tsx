import { type ComponentType, lazy } from "react";

import type { FolioUIComponents } from "./folio-ui";

type Primitives = typeof import("./defaults/primitives");

/** The keys whose defaults come from the lazily loaded primitives. */
const LAZY_KEYS = [
  "Dialog",
  "Select",
  "Menu",
  "Popover",
  "Input",
  "Checkbox",
  "ColorPicker",
] as const satisfies readonly (keyof FolioUIComponents)[];

let loaded: Primitives | undefined;
let loading: Promise<Primitives> | undefined;

/**
 * Load the built-in primitives once; every caller shares the load. A failed
 * load is forgotten, so the next part that renders tries again.
 */
export const loadDefaultPrimitives = (): Promise<Primitives> => {
  loading ??= import("./defaults/primitives").then(
    (primitives) => {
      loaded = primitives;
      return primitives;
    },
    (error: unknown) => {
      loading = undefined;
      throw error;
    },
  );
  return loading;
};

/** The built-in primitives, for a surface whose consumer does not inject every
 *  one of them. */
export const loadPrimitivesFor = async (
  components: Partial<FolioUIComponents> | undefined,
): Promise<void> => {
  if (loaded !== undefined || LAZY_KEYS.every((key) => components?.[key]))
    return;
  await loadDefaultPrimitives();
};

/**
 * Start loading the built-in primitives a surface is about to render, unless
 * the consumer injects every one of them. A failure here is left to the part
 * that renders, which loads again and reports it.
 */
export const preloadDefaultPrimitives = (
  components: Partial<FolioUIComponents> | undefined,
): void => {
  loadPrimitivesFor(components).catch(() => undefined);
};

/**
 * One part of a built-in primitive. Until the primitives load, it suspends to
 * the nearest Suspense boundary, which keeps its fallback in place; a part
 * first rendered after the load renders at once.
 */
export const lazyPart = <Props extends object>(
  pick: (primitives: Primitives) => ComponentType<Props>,
): ComponentType<Props> =>
  lazy(() => {
    const ready = loaded;
    if (ready === undefined)
      return loadDefaultPrimitives().then((primitives) => ({
        default: pick(primitives),
      }));
    // React reads a thenable that settles synchronously without suspending;
    // a resolved Promise would settle a microtask later and suspend once.
    const module = { default: pick(ready) };
    const settled = {
      // oxlint-disable-next-line unicorn/no-thenable -- React.lazy reads this settled thenable synchronously; it is never awaited
      then: (resolve: (value: typeof module) => void) => resolve(module),
    };
    return settled as unknown as Promise<typeof module>;
  });
