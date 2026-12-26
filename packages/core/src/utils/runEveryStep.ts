/**
 * Run every step in order, whichever of them throw, then throw the first error
 * as it was thrown. For a teardown that calls into host code, where one owner
 * that fails must not keep the ones after it from being released, and for
 * telling subscribers of something already recorded, which no one tells them
 * again.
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
