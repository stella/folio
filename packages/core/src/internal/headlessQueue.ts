import {
  getMeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";

/**
 * PDF export and block pagination share a process-wide measurement provider.
 *
 * Keep the provider installed across awaits and restore it before the next
 * build starts, even if a font reader throws.
 */
let headlessQueue: Promise<unknown> = Promise.resolve();

export const runExclusively = <T>(run: () => Promise<T>): Promise<T> => {
  const previous = headlessQueue;
  const execute = async () => {
    const callerProvider = getMeasureProvider();
    try {
      return await run();
    } finally {
      setMeasureProvider(callerProvider);
    }
  };
  const current = previous.then(execute);
  // Keep the chain alive after a rejection: the next caller must still run.
  headlessQueue = current.then(
    () => undefined,
    () => undefined,
  );
  return current;
};
