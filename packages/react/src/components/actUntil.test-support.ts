import { act } from "react";

const DEADLINE_MS = 4000;

/**
 * Lets the editor work until `done` holds or the deadline passes. Reading a
 * file takes as many turns as the machine needs, so a test waits for the
 * outcome, never for a number of turns. The caller asserts the outcome.
 */
export const actUntil = async (done: () => boolean): Promise<void> => {
  const deadline = performance.now() + DEADLINE_MS;
  while (!done() && performance.now() < deadline) {
    // oxlint-disable-next-line no-await-in-loop -- each turn has to settle before the next look.
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 5));
    });
  }
};
