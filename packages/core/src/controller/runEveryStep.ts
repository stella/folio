/**
 * Run every step in order, whichever of them throw, then throw the first error
 * as it was thrown. For a teardown that calls into host code: one owner that
 * fails must not keep the ones after it from being released.
 */
export const runEveryStep = (steps: readonly (() => void)[]): void => {
  let failure: { error: unknown } | undefined;
  for (const step of steps) {
    try {
      step();
    } catch (error) {
      failure ??= { error };
    }
  }
  if (failure !== undefined) throw failure.error;
};
